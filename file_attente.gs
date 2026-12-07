/**
 * FILE D'ATTENTE
 *
 * Construit l'onglet "À céduler" : la liste de tous les rendez-vous qui
 * attendent d'être placés dans le calendrier d'un technicien, lue dans
 * les calendriers d'attente (CALENDRIERS_FILE). Quand un rendez-vous est
 * cédulé, il est déplacé vers le calendrier du technicien : au prochain
 * rafraîchissement, il passe de lui-même au statut "Cédulé". Les
 * rendez-vous à venir des calendriers des techniciens sont en effet
 * listés à la suite de la file, avec leur date, pour donner une vue
 * d'ensemble.
 *
 * Pour chaque rendez-vous, tout est déduit de ce qui est déjà saisi au
 * calendrier, sans rien demander de plus :
 *   - le secteur, du code en tête du titre ("jonq", "chicn", "st-fé") ;
 *   - le référent et la priorité, de la description (Tanguay, Phoenix) ;
 *   - le technicien voulu, d'une ligne "marc" ou "christian" ;
 *   - l'état, des notes habituelles ("lm 23-11", "attendre pièce") ;
 *   - des alertes quand quelque chose cloche (adresse absente, secteur
 *     du titre différent de la ville de l'adresse).
 *
 * Les codes de secteur et les référents sont traduits par l'onglet
 * "Correspondances", que l'utilisatrice peut corriger et compléter : un
 * code inconnu ressort en alerte, il suffit de l'y ajouter.
 *
 * Chaque ligne reçoit aussi des colonnes calculées, que les tableaux de
 * bord lisent par formules : le statut (prêt ou bloqué, et pourquoi), le
 * nombre de rendez-vous du même client, le lien vers l'événement dans
 * Google Agenda et un texte de recherche sans accents.
 *
 * RÈGLE ABSOLUE : ce fichier ne modifie AUCUN calendrier. Il ne fait que
 * lire. L'onglet est reconstruit au complet à chaque appel ; rien n'y est
 * saisi à la main, donc rien n'est à préserver.
 *
 * Organisation : les fonctions du haut parlent à Google (calendriers,
 * feuilles). Celles de la section ANALYSE ne touchent à rien d'autre que
 * du texte, pour pouvoir être vérifiées sans calendrier.
 *
 * Dépend de normaliser_, lireTable_, champ_ (import.gs), alerte et des
 * constantes de config.gs.
 */

// ---------------------------------------------------------------------------
// RÉGLAGES
// ---------------------------------------------------------------------------

// Calendriers d'attente (nom comparé sans accents, casse ni espaces en
// trop) et type de rendez-vous qu'ils contiennent. Tout ce qui est dans
// "pièces" est un suivi d'installation : les pièces sont arrivées.
var CALENDRIERS_FILE = [
  { nom: 'nYOLAINE cedule', suivi: false },
  { nom: 'pièces',          suivi: true }
];

var SHEET_FILE            = 'À céduler';
var SHEET_CORRESPONDANCES = 'Correspondances';

// Fenêtre de lecture, large exprès : un rendez-vous en attente est posé
// à sa date de traitement (passé) ou stationné plus loin (futur).
var FILE_JOURS_AVANT = 365;
var FILE_JOURS_APRES = 365;

// Titres (normalisés) d'événements qui ne sont pas des rendez-vous.
var FILE_TITRES_EXCLUS = ['conge'];

// Priorités. Celle d'un référent vient de l'onglet Correspondances ; un
// tag #BRIS ou [BRIS] dans le titre ou la description fait monter un
// rendez-vous à PRIORITE_BRIS, sauf s'il était déjà plus prioritaire.
var PRIORITE_BRIS   = 2;
var PRIORITE_DEFAUT = 3;
var PRIORITE_NOTE   = 9;   // événements sans adresse ni client, listés à la fin

// Dans Correspondances, secteur à donner aux noms de ville trop vagues
// pour situer une adresse ("Saguenay") : ils sont reconnus, mais jamais
// comparés au secteur du titre.
var SECTEUR_GENERIQUE = '(générique)';

// Zones dont les rendez-vous sont normalement faits par Félix lui-même :
// ils sortent de la file des techniciens, sauf si un technicien est nommé
// dans la description.
var ZONES_FAITES_PAR_FELIX = ['Bas-Saguenay'];

// Statuts écrits dans la colonne Statut. Les tableaux de bord et leurs
// couleurs s'appuient sur ces textes : les changer ici oblige à ajuster
// les règles de couleur des onglets.
var STATUT_PRET          = 'Prêt';
var STATUT_RAPPEL        = 'Rappel à faire';
var STATUT_REPORTE       = 'Reporté, à suivre';
var STATUT_ANNULATION    = 'Annulation, à suivre';
var STATUT_ATTENTE_PIECE = 'Attente pièce';
var STATUT_FELIX         = 'Fait par Félix';
// Rendez-vous déjà placé dans le calendrier d'un technicien, à venir.
var STATUT_CEDULE        = 'Cédulé';

var ENTETES_FILE = [
  'Priorité', 'Jours', 'Reçu le', 'Zone', 'Secteur', 'Client', 'Référent', 'No de bon',
  'Type', 'Technicien', 'État', 'Téléphone', 'Adresse', 'Alerte', 'Note',
  'Titre au calendrier', 'ID événement',
  'Statut', 'Prêt', 'Nb RDV client', 'Lien agenda', 'Recherche', 'Choix', 'Calendrier', 'Mis à jour',
  'Date du RDV'
];

// Position (à partir de 1) des colonnes qui doivent rester de vrais nombres.
var COLONNES_NOMBRE_FILE = [1, 2, 20];

// Largeur de chaque colonne de l'onglet À céduler, appliquée seulement à
// sa création (ensuite, les largeurs ajustées à la main sont respectées).
var LARGEURS_FILE = [60, 50, 85, 110, 130, 210, 120, 100, 60, 85, 190, 110, 280, 220, 320, 240, 60,
                     140, 50, 60, 90, 200, 260, 120, 120, 120];

// ---------------------------------------------------------------------------
// POINT D'ENTRÉE
// ---------------------------------------------------------------------------

function mettreAJourFileAttente(silencieux) {
  var ss = SpreadsheetApp.getActive();
  var tz = ss.getSpreadsheetTimeZone();

  var correspondances = lireCorrespondances_(ss);
  if (!correspondances) { return; }   // l'alerte a déjà été affichée

  var techniciens = nomsTechniciens_(ss);
  var lecture = lireEvenementsFile_(ss, techniciens);
  var maintenant = new Date();

  var lignes = [];
  for (var i = 0; i < lecture.evenements.length; i++) {
    var r = analyserEvenementFile_(lecture.evenements[i], correspondances, techniciens, maintenant);
    if (r) { lignes.push(r); }
  }

  // La file d'abord (plus prioritaire, puis le plus ancien), ensuite les
  // rendez-vous déjà cédulés, en ordre de date.
  lignes.sort(function (a, b) {
    var ca = a.dateRdv ? 1 : 0, cb = b.dateRdv ? 1 : 0;
    if (ca !== cb) { return ca - cb; }
    if (ca) { return a.dateRdv.getTime() - b.dateRdv.getTime(); }
    if (a.priorite !== b.priorite) { return a.priorite - b.priorite; }
    return b.jours - a.jours;
  });

  completerFile_(lignes);

  var actif = ss.getActiveSheet();
  ecrireFile_(ss, lignes, tz, maintenant);
  if (actif) { ss.setActiveSheet(actif); }

  var nbRdv = 0, nbPrets = 0, nbAlertes = 0, nbCedules = 0;
  for (var k = 0; k < lignes.length; k++) {
    if (lignes[k].dateRdv) { nbCedules++; continue; }
    if (lignes[k].priorite !== PRIORITE_NOTE) { nbRdv++; }
    if (lignes[k].pret === 'OUI') { nbPrets++; }
    if (lignes[k].alerte) { nbAlertes++; }
  }

  var message = nbRdv + ' rendez-vous pas encore cédulés, dont ' + nbPrets + ' prêts à céduler.\n' +
    nbCedules + ' rendez-vous déjà cédulés et à venir.';
  if (nbAlertes) {
    message += '\n\n' + nbAlertes + ' ligne(s) avec une alerte, à regarder dans la colonne Alerte.';
  }
  if (lecture.introuvables.length) {
    message += '\n\nCalendrier(s) introuvable(s) avec ce compte : ' + lecture.introuvables.join(', ') + '.';
  }
  if (silencieux === true) { return; }
  SpreadsheetApp.getUi().alert('File mise à jour', message, SpreadsheetApp.getUi().ButtonSet.OK);
}

// ---------------------------------------------------------------------------
// LECTURE (calendriers, Correspondances, Paramètres)
// ---------------------------------------------------------------------------

/**
 * Lit les calendriers d'attente, puis les rendez-vous à venir dans les
 * calendriers des techniciens, et retourne { evenements, introuvables }.
 * Chaque événement est ramené à un objet simple, sans rien qui dépende
 * encore du calendrier : { suivi, titre, lieu, description, cree, id,
 * calendrier, lien }. La description est déjà convertie en texte, un
 * élément par ligne. Un rendez-vous déjà cédulé porte en plus
 * { dateRdv, technicienCedule }.
 */
function lireEvenementsFile_(ss, techniciens) {
  var maintenant = new Date();
  var debut = new Date(maintenant.getTime() - FILE_JOURS_AVANT * 86400000);
  var fin   = new Date(maintenant.getTime() + FILE_JOURS_APRES * 86400000);

  var tousLesCalendriers = CalendarApp.getAllCalendars();
  var evenements = [];
  var introuvables = [];

  for (var c = 0; c < CALENDRIERS_FILE.length; c++) {
    var voulu = CALENDRIERS_FILE[c];
    var cal = null;
    for (var k = 0; k < tousLesCalendriers.length; k++) {
      if (normaliser_(tousLesCalendriers[k].getName()) === normaliser_(voulu.nom)) {
        cal = tousLesCalendriers[k];
        break;
      }
    }
    if (!cal) { introuvables.push(voulu.nom); continue; }

    var liens = liensAgenda_(cal.getId(), debut, fin);
    var events = cal.getEvents(debut, fin);
    for (var i = 0; i < events.length; i++) {
      var ev = events[i];
      evenements.push({
        suivi: voulu.suivi,
        titre: ev.getTitle() || '',
        lieu: ev.getLocation() || '',
        description: texteDescription_(ev.getDescription()),
        cree: ev.getDateCreated(),
        id: ev.getId(),
        calendrier: cal.getName(),
        lien: liens[ev.getId()] || lienAgenda_(ev.getId(), cal.getId())
      });
    }
  }

  // Rendez-vous déjà cédulés : ceux d'aujourd'hui et des jours à venir
  // dans le calendrier de chaque technicien. Les congés, les journées
  // entières et les événements Entrepôt et Dîner n'en sont pas.
  var aujourdhui = new Date(maintenant.getFullYear(), maintenant.getMonth(), maintenant.getDate());
  var noms = techniciens || [];
  for (var t = 0; t < noms.length; t++) {
    var nomCalTech = nomCalendrierTechnicien_(ss, noms[t]);
    var calTech = null;
    if (nomCalTech) {
      // Même recherche que l'optimiseur de routes (nom exact), puis une
      // recherche plus souple, sans accents ni casse.
      var exacts = CalendarApp.getCalendarsByName(nomCalTech);
      if (exacts.length) { calTech = exacts[0]; }
      for (var q = 0; !calTech && q < tousLesCalendriers.length; q++) {
        if (normaliser_(tousLesCalendriers[q].getName()) === normaliser_(nomCalTech)) { calTech = tousLesCalendriers[q]; }
      }
    }
    if (!calTech) { introuvables.push((nomCalTech || 'calendrier') + ' (' + noms[t] + ')'); continue; }

    var liensTech = liensAgenda_(calTech.getId(), aujourdhui, fin);
    var rdvs = calTech.getEvents(aujourdhui, fin);
    for (var j = 0; j < rdvs.length; j++) {
      var rdv = rdvs[j];
      if (rdv.isAllDayEvent()) { continue; }
      if (normaliser_(rdv.getTitle() || '').indexOf('conge') === 0) { continue; }
      if (typeof genreEvenementSpecial_ === 'function' && genreEvenementSpecial_(rdv)) { continue; }
      evenements.push({
        suivi: false,
        titre: rdv.getTitle() || '',
        lieu: rdv.getLocation() || '',
        description: texteDescription_(rdv.getDescription()),
        cree: rdv.getDateCreated(),
        id: rdv.getId(),
        calendrier: calTech.getName(),
        lien: liensTech[rdv.getId()] || lienAgenda_(rdv.getId(), calTech.getId()),
        dateRdv: rdv.getStartTime(),
        technicienCedule: noms[t]
      });
    }
  }

  return { evenements: evenements, introuvables: introuvables };
}

/**
 * Lien officiel de chaque événement d'un calendrier, tel que Google le
 * fournit (service avancé "Google Calendar API", à activer dans
 * l'éditeur). Un seul appel par calendrier, ou presque : la liste arrive
 * par pages de 2500. Retourne { identifiant de l'événement : lien },
 * avec le même identifiant que CalendarApp ("...@google.com").
 *
 * Si le service n'est pas activé ou échoue, retourne ce qui a été lu :
 * les liens manquants sont alors bâtis par lienAgenda_.
 */
function liensAgenda_(idCalendrier, debut, fin) {
  var liens = {};
  try {
    var jeton = null;
    do {
      var options = {
        timeMin: debut.toISOString(),
        timeMax: fin.toISOString(),
        singleEvents: true,
        maxResults: 2500,
        fields: 'nextPageToken,items(iCalUID,htmlLink)'
      };
      if (jeton) { options.pageToken = jeton; }

      var reponse = Calendar.Events.list(idCalendrier, options);
      var items = reponse.items || [];
      for (var i = 0; i < items.length; i++) {
        if (items[i].iCalUID && items[i].htmlLink && !liens[items[i].iCalUID]) {
          liens[items[i].iCalUID] = items[i].htmlLink;
        }
      }
      jeton = reponse.nextPageToken;
    } while (jeton);
  } catch (e) {
    // Service avancé absent ou refusé : on se rabat sur lienAgenda_.
  }
  return liens;
}

/**
 * Lien de secours vers un événement, bâti à la main quand liensAgenda_
 * n'a rien donné. Google encode ensemble l'identifiant de l'événement
 * (sans son "@google.com") et celui du calendrier, dont il abrège la fin.
 */
function lienAgenda_(idEvenement, idCalendrier) {
  var court = String(idEvenement || '').split('@')[0];
  if (!court || !idCalendrier) { return ''; }
  var calendrier = String(idCalendrier)
    .replace(/@group\.calendar\.google\.com$/, '@g')
    .replace(/@gmail\.com$/, '@m');
  var eid = Utilities.base64Encode(court + ' ' + calendrier).replace(/=+$/, '');
  return 'https://www.google.com/calendar/event?eid=' + eid;
}

/**
 * Lit l'onglet Correspondances : à gauche la table des secteurs (Code,
 * Secteur, Zone), à droite celle des référents (Mot-clé, Référent,
 * Priorité). Chaque table est repérée par l'en-tête de sa première
 * colonne, peu importe où elle se trouve dans l'onglet.
 *
 * Retourne { secteurs, referents }, ou null (après une alerte) si
 * l'onglet ou la table des secteurs manque.
 */
function lireCorrespondances_(ss) {
  var sh = ss.getSheetByName(SHEET_CORRESPONDANCES);
  if (!sh) {
    alerte('Onglet "' + SHEET_CORRESPONDANCES + '" introuvable.\n\n' +
           'Il contient la table des codes de secteur et celle des référents, ' +
           'la file ne peut pas être construite sans lui.');
    return null;
  }

  var valeurs = sh.getDataRange().getDisplayValues();
  var correspondances = construireCorrespondances_(valeurs);

  if (!correspondances.nbSecteurs) {
    alerte('La table des secteurs de l\'onglet "' + SHEET_CORRESPONDANCES + '" est vide ou introuvable.\n\n' +
           'Elle doit avoir une colonne dont l\'en-tête est "Code", suivie de "Secteur" et "Zone".');
    return null;
  }
  return correspondances;
}

/**
 * Noms des techniciens, tels qu'écrits dans Paramètres. Servent à
 * reconnaître "marc" ou "christian" dans une description.
 */
function nomsTechniciens_(ss) {
  var shParams = ss.getSheetByName(SHEET_PARAMS);
  if (!shParams) { return []; }

  var table = lireTable_(shParams, COL_TECH_NOM);
  var noms = [];
  for (var i = 0; i < table.length; i++) {
    var nom = String(champ_(table[i], COL_TECH_NOM) || '').trim();
    if (nom) { noms.push(nom); }
  }
  return noms;
}

/**
 * Nom du calendrier d'un technicien, lu dans le tableau des techniciens
 * de l'onglet Paramètres (colonne "Nom du calendrier"). Chaîne vide si
 * le technicien ou l'onglet est introuvable.
 */
function nomCalendrierTechnicien_(ss, nomTech) {
  var shParams = ss ? ss.getSheetByName(SHEET_PARAMS) : null;
  if (!shParams) { return ''; }

  var table = lireTable_(shParams, COL_TECH_NOM);
  for (var i = 0; i < table.length; i++) {
    if (normaliser_(champ_(table[i], COL_TECH_NOM)) === normaliser_(nomTech)) {
      return String(champ_(table[i], COL_TECH_CALENDAR) || '').trim();
    }
  }
  return '';
}

// ---------------------------------------------------------------------------
// ÉCRITURE
// ---------------------------------------------------------------------------

/**
 * Réécrit l'onglet À céduler au complet. La mise en forme (largeurs,
 * règles de couleur) n'est posée qu'à la création de l'onglet ; ensuite
 * seules les en-têtes, les valeurs et le filtre sont refaits, en quelques
 * appels.
 */
function ecrireFile_(ss, lignes, tz, maintenant) {
  var nbCols = ENTETES_FILE.length;
  var feuille = ss.getSheetByName(SHEET_FILE);
  if (!feuille) { feuille = creerFeuilleFile_(ss); }

  var filtre = feuille.getFilter();
  if (filtre) { filtre.remove(); }

  // Un onglet créé par une version précédente a moins de colonnes.
  if (feuille.getMaxColumns() < nbCols) {
    feuille.insertColumnsAfter(feuille.getMaxColumns(), nbCols - feuille.getMaxColumns());
  }
  feuille.getRange(1, 1, 1, nbCols).setValues([ENTETES_FILE])
    .setFontWeight('bold').setBackground(COULEUR_ENTETE).setFontColor('#ffffff')
    .setVerticalAlignment('middle');

  var nbLignes = lignes.length;
  if (feuille.getMaxRows() < nbLignes + 1) {
    feuille.insertRowsAfter(feuille.getMaxRows(), nbLignes + 1 - feuille.getMaxRows());
  }
  feuille.getRange(2, 1, feuille.getMaxRows() - 1, nbCols).clearContent();

  if (nbLignes) {
    var horodatage = Utilities.formatDate(maintenant, tz, 'yyyy-MM-dd HH:mm');
    var valeurs = [];
    for (var i = 0; i < nbLignes; i++) {
      var L = lignes[i];
      valeurs.push([
        L.priorite, L.jours, Utilities.formatDate(L.cree, tz, 'yyyy-MM-dd'),
        L.zone, L.secteur, L.client, L.referent, L.bon,
        L.type, L.technicien, L.etat, L.telephone, L.adresse, L.alerte, L.note,
        L.titre, L.id,
        L.statut, L.pret, L.nbClient, L.lien, L.recherche, L.choix, L.calendrier,
        (i === 0) ? horodatage : '',
        L.dateRdv ? Utilities.formatDate(L.dateRdv, tz, 'yyyy-MM-dd HH:mm') : ''
      ]);
    }

    // Texte brut partout (un téléphone qui commence par "+" ou un titre
    // qui commence par "=" serait sinon pris pour une formule), sauf les
    // colonnes de nombres, qui doivent rester de vrais nombres pour le tri
    // et pour les formules des tableaux de bord.
    var plage = feuille.getRange(2, 1, nbLignes, nbCols);
    plage.setNumberFormat('@');
    feuille.getRange(2, 1, nbLignes, 2).setNumberFormat('0');
    for (var n = 0; n < COLONNES_NOMBRE_FILE.length; n++) {
      feuille.getRange(2, COLONNES_NOMBRE_FILE[n], nbLignes, 1).setNumberFormat('0');
    }
    plage.setValues(valeurs);
  }

  feuille.getRange(1, 1, Math.max(2, nbLignes + 1), nbCols).createFilter();
}

function creerFeuilleFile_(ss) {
  var nbCols = ENTETES_FILE.length;
  var feuille = ss.insertSheet(SHEET_FILE, ss.getSheets().length);

  if (feuille.getMaxColumns() > nbCols) {
    feuille.deleteColumns(nbCols + 1, feuille.getMaxColumns() - nbCols);
  }

  feuille.getRange(1, 1, 1, nbCols).setValues([ENTETES_FILE])
    .setFontWeight('bold').setBackground(COULEUR_ENTETE).setFontColor('#ffffff')
    .setVerticalAlignment('middle');
  feuille.setFrozenRows(1);

  for (var c = 0; c < nbCols; c++) { feuille.setColumnWidth(c + 1, LARGEURS_FILE[c]); }

  var corps = feuille.getRange(2, 1, feuille.getMaxRows() - 1, nbCols);
  corps.setVerticalAlignment('middle').setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
  feuille.getRange(2, 1, feuille.getMaxRows() - 1, 2).setHorizontalAlignment('center');
  feuille.hideColumns(17);   // l'ID d'événement, utile au code seulement

  // Trois repères visuels, posés une fois pour toutes : priorité 1,
  // longue attente, alerte.
  var colPriorite = feuille.getRange('A2:A');
  var colJours    = feuille.getRange('B2:B');
  var colAlerte   = feuille.getRange('N2:N');
  feuille.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberEqualTo(1).setBackground('#f9cb9c').setBold(true)
      .setRanges([colPriorite]).build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberGreaterThanOrEqualTo(60).setBackground('#f4cccc')
      .setRanges([colJours]).build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenCellNotEmpty().setFontColor('#cc0000').setBold(true)
      .setRanges([colAlerte]).build()
  ]);

  return feuille;
}

// ---------------------------------------------------------------------------
// ANALYSE (texte seulement, aucun appel à Google à partir d'ici)
// ---------------------------------------------------------------------------

/**
 * Description d'un événement ramenée à du texte simple, une idée par
 * ligne. Google Agenda y met du HTML : les fins de paragraphe et les
 * retours forcés deviennent de vrais sauts de ligne, le reste des
 * balises disparaît.
 */
function texteDescription_(description) {
  return String(description || '')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(p|div|li|h\d)>/gi, '\n')
    .replace(/<[^>]+>/g, '')
    .replace(/&nbsp;/g, ' ')
    .replace(/&#39;|&apos;/g, "'")
    .replace(/&quot;/g, '"')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&amp;/g, '&')
    .replace(/\r/g, '')
    .trim();
}

/**
 * Clé de comparaison d'un code de secteur ou d'un nom de ville : sans
 * accents ni casse (normaliser_), et sans la ponctuation qui varie d'une
 * saisie à l'autre. "ST-FÉ", "st fé" et "St.Fé" donnent tous "st fe".
 * Répare aussi les "é" mal encodés que Google Maps laisse parfois dans
 * une adresse ("Saint-FÃ©licien").
 */
function cleFile_(texte) {
  return normaliser_(String(texte || '').replace(/Ã©|ã©/g, 'é'))
    .replace(/[.\-_'’,]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

/**
 * Transforme les valeurs brutes de l'onglet Correspondances en tables
 * de recherche. Voir lireCorrespondances_ pour la forme attendue.
 */
function construireCorrespondances_(valeurs) {
  var secteurs = {};
  var referents = [];
  var nbSecteurs = 0;

  var posSecteurs = trouverEntete_(valeurs, 'code');
  if (posSecteurs) {
    for (var r = posSecteurs.ligne + 1; r < valeurs.length; r++) {
      var code = cleFile_(valeurs[r][posSecteurs.colonne]);
      var secteur = String(valeurs[r][posSecteurs.colonne + 1] || '').trim();
      if (!code || !secteur) { continue; }
      secteurs[code] = { secteur: secteur, zone: String(valeurs[r][posSecteurs.colonne + 2] || '').trim() };
      nbSecteurs++;
    }
  }

  var posReferents = trouverEntete_(valeurs, 'mot-cle');
  if (posReferents) {
    for (var q = posReferents.ligne + 1; q < valeurs.length; q++) {
      var motCle = normaliser_(valeurs[q][posReferents.colonne]);
      var nom = String(valeurs[q][posReferents.colonne + 1] || '').trim();
      if (!motCle || !nom) { continue; }
      var priorite = Number(String(valeurs[q][posReferents.colonne + 2] || '').replace(',', '.'));
      referents.push({ motCle: motCle, nom: nom, priorite: (priorite > 0) ? priorite : PRIORITE_DEFAUT });
    }
  }

  return { secteurs: secteurs, referents: referents, nbSecteurs: nbSecteurs };
}

function trouverEntete_(valeurs, entete) {
  for (var r = 0; r < valeurs.length; r++) {
    for (var c = 0; c < valeurs[r].length; c++) {
      if (normaliser_(valeurs[r][c]) === entete) { return { ligne: r, colonne: c }; }
    }
  }
  return null;
}

/**
 * Analyse un événement d'un calendrier d'attente et retourne la ligne à
 * afficher, ou null s'il ne s'agit pas d'un rendez-vous (CONGÉ, etc.).
 *
 * evenement : { suivi, titre, lieu, description, cree, id, calendrier, lien }.
 */
function analyserEvenementFile_(evenement, correspondances, techniciens, maintenant) {
  var titre = String(evenement.titre || '').trim();
  var lieu = String(evenement.lieu || '').trim();
  var description = String(evenement.description || '');
  var descNorm = normaliser_(description);

  if (FILE_TITRES_EXCLUS.indexOf(normaliser_(titre)) !== -1) { return null; }

  var jours = Math.max(0, Math.floor((maintenant.getTime() - evenement.cree.getTime()) / 86400000));

  // Ni adresse ni "/" dans le titre : une note que l'utilisatrice s'est
  // laissée ("pieces tanguay"), pas un client à céduler. On la montre
  // quand même, à la toute fin, plutôt que de la faire disparaître.
  if (!lieu && titre.indexOf('/') === -1) {
    if (evenement.dateRdv) { return null; }   // dans un calendrier de technicien : pas un rendez-vous
    return {
      priorite: PRIORITE_NOTE, jours: jours, cree: evenement.cree,
      zone: '', secteur: '', client: titre, referent: '', bon: '',
      type: 'Note', technicien: '', etat: '', telephone: '', adresse: '',
      alerte: '', note: uneLigne_(description, 200), titre: titre, id: evenement.id,
      statut: '', pret: 'NON', nbClient: '', lien: evenement.lien || '',
      recherche: '', choix: '', calendrier: evenement.calendrier || ''
    };
  }

  var decoupe = decouperTitreFile_(titre, correspondances.secteurs);
  var parAdresse = secteurDepuisAdresse_(lieu, correspondances.secteurs);
  var parTitre = decoupe.code ? correspondances.secteurs[cleFile_(decoupe.code)] : null;

  var alertes = [];
  if (!lieu) { alertes.push('Adresse manquante'); }

  var secteur = '', zone = '';
  if (parTitre) {
    secteur = parTitre.secteur; zone = parTitre.zone;
  } else if (parAdresse.trouve && parAdresse.trouve.secteur !== SECTEUR_GENERIQUE) {
    secteur = parAdresse.trouve.secteur; zone = parAdresse.trouve.zone;
  }

  if (decoupe.code && !parTitre) {
    alertes.push('Code de secteur inconnu : ' + decoupe.code);
  } else if (!secteur) {
    alertes.push('Secteur introuvable');
  }

  // L'adresse dit-elle la même chose que le titre ? Une ville inconnue
  // de Correspondances est presque toujours une adresse mal reconnue par
  // Google Maps (un client de Jonquière placé à Trois-Rivières).
  if (lieu && parAdresse.ville && !parAdresse.trouve) {
    alertes.push('Ville de l\'adresse inconnue : ' + parAdresse.ville);
  } else if (parTitre && parAdresse.trouve && parAdresse.trouve.secteur !== SECTEUR_GENERIQUE &&
             !memeSecteur_(parTitre.secteur, parAdresse.trouve.secteur)) {
    alertes.push('Titre : ' + parTitre.secteur + ', adresse : ' + parAdresse.trouve.secteur);
  }

  var ref = trouverReferent_(descNorm, correspondances.referents);
  var priorite = ref ? ref.priorite : PRIORITE_DEFAUT;
  var texteTags = normaliser_(titre) + ' ' + descNorm;
  if (/(#bris\b|\[bris\])/.test(texteTags) && priorite > PRIORITE_BRIS) { priorite = PRIORITE_BRIS; }

  var estSuivi = evenement.suivi || /(#suivi\b|\[suivi\])/.test(normaliser_(titre)) ||
                 (!!evenement.dateRdv && /\btype\s*:\s*suivi/.test(descNorm));

  var ligne = {
    priorite: priorite,
    jours: jours,
    cree: evenement.cree,
    zone: zone,
    secteur: secteur,
    client: decoupe.client,
    referent: ref ? ref.nom : '',
    bon: trouverNumeroBon_(description),
    type: estSuivi ? 'Suivi' : 'Appel',
    technicien: trouverTechnicien_(description, techniciens),
    etat: trouverEtat_(descNorm),
    telephone: trouverTelephones_(description),
    adresse: lieu,
    alerte: alertes.join(' | '),
    note: uneLigne_(description, 200),
    titre: titre,
    id: evenement.id,
    nbClient: 1,
    lien: evenement.lien || '',
    choix: '',
    calendrier: evenement.calendrier || ''
  };

  if (evenement.dateRdv) {
    // Déjà au calendrier d'un technicien : ni prêt ni bloqué, cédulé.
    ligne.dateRdv = evenement.dateRdv;
    ligne.technicien = evenement.technicienCedule || ligne.technicien;
    ligne.statut = STATUT_CEDULE;
    ligne.pret = 'NON';
  } else {
    ligne.statut = statutFile_(ligne, texteTags);
    ligne.pret = (STATUTS_PRETS.indexOf(ligne.statut) !== -1) ? 'OUI' : 'NON';
  }
  ligne.recherche = texteRecherche_(ligne, description);
  return ligne;
}

// Statuts qui laissent un rendez-vous dans la liste des prêts à céduler.
var STATUTS_PRETS = [STATUT_PRET, STATUT_RAPPEL, STATUT_REPORTE, STATUT_ANNULATION];

/**
 * Statut d'un rendez-vous, un seul mot d'ordre par dossier. Du plus
 * bloquant au moins bloquant :
 *   - Fait par Félix : zone qu'il couvre lui-même (sans technicien nommé),
 *     "c'est Félix qui va le faire", ou tag #FELIX ;
 *   - Attente pièce : "attendre la pièce", "manque une pièce", ou, pour un
 *     appel, "envoyé à Félix" (la pièce n'est pas encore arrivée : quand
 *     elle arrive, le rendez-vous est recréé dans le calendrier pièces) ;
 *   - Annulation, Reporté, Rappel : le dossier reste à céduler, mais un
 *     suivi est à faire auprès du client ;
 *   - Prêt.
 *
 * texteTags : titre et description normalisés (sans accents ni casse).
 */
function statutFile_(ligne, texteTags) {
  var t = String(texteTags || '');

  var zoneFelix = ZONES_FAITES_PAR_FELIX.indexOf(ligne.zone) !== -1 && !ligne.technicien;
  if (zoneFelix || /felix qui va (le|la|les) faire/.test(t) || /(#felix\b|\[felix\])/.test(t)) {
    return STATUT_FELIX;
  }

  var attente = /attend(re|ons)? (la |les |l'autre |que )?(piece|le tout)|piece[s]? (a venir|en commande)|manque une piece/.test(t);
  var chezFelix = ligne.type !== 'Suivi' && /envo(ie|ye)[a-z]*( ca)? a felix/.test(t);
  if (attente || chezFelix) { return STATUT_ATTENTE_PIECE; }

  if (/cancell|annul/.test(t)) { return STATUT_ANNULATION; }
  if (/apres les fetes|en janvier|debut (de )?janvier|au printemps/.test(t)) { return STATUT_REPORTE; }
  if (/\blm\s*(?:dimanche|lundi|mardi|mercredi|jeudi|vendredi|samedi)?\s*\d{1,2}\s*[-+*\/]\s*\d{1,2}/.test(t)) {
    return STATUT_RAPPEL;
  }
  return STATUT_PRET;
}

/**
 * Texte dans lequel la recherche des tableaux de bord fouille : tout ce
 * qui identifie le dossier, sans accents ni casse. Les téléphones y sont
 * aussi écrits sans tirets, pour être trouvés des deux façons.
 */
function texteRecherche_(ligne, description) {
  var telephones = [];
  var re = /\(?(\d{3})\)?[\s\-+.]?(\d{3})[\s\-+.]?(\d{4})(?!\d)/g, m;
  var texte = String(description || '');
  while ((m = re.exec(texte)) !== null) {
    telephones.push(m[1] + '-' + m[2] + '-' + m[3], m[1] + m[2] + m[3]);
  }
  var morceaux = [ligne.client, ligne.secteur, ligne.zone, ligne.referent, ligne.bon,
                  ligne.technicien, ligne.adresse, telephones.join(' '), ligne.note];
  return normaliser_(morceaux.join(' ').replace(/Ã©|ã©/g, 'é'));
}

/**
 * Deuxième passe, une fois toutes les lignes analysées : compte les
 * rendez-vous d'un même client (à jumeler dans une même visite) et donne
 * à chaque rendez-vous un libellé unique, utilisé par la liste de choix
 * de l'onglet Céduler.
 */
function completerFile_(lignes) {
  var parClient = {};
  for (var i = 0; i < lignes.length; i++) {
    if (lignes[i].priorite === PRIORITE_NOTE || lignes[i].dateRdv) { continue; }
    var cle = cleFile_(lignes[i].client);
    if (cle) { parClient[cle] = (parClient[cle] || 0) + 1; }
  }

  var dejaVus = {};
  for (var k = 0; k < lignes.length; k++) {
    var L = lignes[k];
    // Un rendez-vous déjà cédulé ne compte pas dans les jumelages et n'a
    // pas de libellé : il ne doit pas être offert dans la liste de choix.
    if (L.priorite === PRIORITE_NOTE || L.dateRdv) { continue; }

    L.nbClient = parClient[cleFile_(L.client)] || 1;

    var libelle = [L.client, L.secteur || 'secteur inconnu', L.bon || L.type].join(' · ');
    var n = (dejaVus[libelle] || 0) + 1;
    dejaVus[libelle] = n;
    L.choix = (n > 1) ? libelle + ' (' + n + ')' : libelle;
  }
}

/**
 * Découpe un titre d'événement en { code, client }.
 *
 * Forme habituelle : "03-12/ alma / GILLES GAGNON / MONIQUE SIMARD",
 * soit une date de saisie, le code de secteur, puis le ou les noms. La
 * date est facultative et s'écrit de bien des façons ("02-DEC/",
 * "09/09 ", "26+10 /") ; elle est retirée sans être interprétée. Les
 * tags ([SUIVI], #BRIS) sont retirés aussi.
 *
 * Sans "/" pour séparer le code du nom ("LA DORÉ  NADIA DUPUIS"), on
 * cherche si le début du titre est un code connu de Correspondances.
 */
function decouperTitreFile_(titre, secteurs) {
  var MOIS = '(?:janv?|f[ée]v|mars?|avr|mai|juin|juil|ao[uû]t|sept?|oct|nov|d[ée]c)[a-zéû]*';
  var reDate = new RegExp('^\\s*\\d{1,2}\\s*[-\\/+ ]\\s*(?:\\d{1,2}|' + MOIS + ')(?:\\s*[-\\/ ]?\\s*20\\d\\d)?', 'i');

  var t = String(titre || '')
    .replace(/\[(suivi|bris|info)\]|#(suivi|bris|info)\b/gi, ' ')
    .replace(/^[\s\/\-+]+/, '');
  t = t.replace(reDate, '').replace(/^[\s\/\-+]+/, '');

  var morceaux = t.split('/');
  var parts = [];
  for (var i = 0; i < morceaux.length; i++) {
    var m = morceaux[i].replace(/\s+/g, ' ').trim();
    if (m) { parts.push(m); }
  }

  if (parts.length >= 2) {
    return { code: parts[0], client: parts.slice(1).join(' / ') };
  }

  // Un seul morceau : le code est peut-être collé au nom, sans "/".
  var seul = parts[0] || '';
  var mots = seul.split(' ');
  for (var n = Math.min(3, mots.length - 1); n >= 1; n--) {
    var debut = mots.slice(0, n).join(' ');
    if (secteurs[cleFile_(debut)]) {
      return { code: debut, client: mots.slice(n).join(' ') };
    }
  }
  return { code: '', client: seul };
}

/**
 * Ville d'une adresse telle que Google Maps l'écrit ("..., Jonquière,
 * QC G7X 7V3, Canada") et sa correspondance dans la table des secteurs.
 * Retourne { ville, trouve } ; ville est '' si l'adresse n'a pas cette
 * forme (adresse tapée à la main), trouve est null si la ville n'est
 * pas dans Correspondances.
 */
function secteurDepuisAdresse_(lieu, secteurs) {
  var propre = String(lieu || '').replace(/Ã©|ã©/g, 'é');
  var m = propre.match(/,\s*([^,]+?)\s*,\s*Q[Cc]\b/);
  if (!m) { return { ville: '', trouve: null }; }

  var ville = m[1].replace(/^municipalit[ée] de\s+/i, '').trim();
  return { ville: ville, trouve: secteurs[cleFile_(ville)] || null };
}

/**
 * Deux secteurs sont "le même" si l'un des noms commence par l'autre :
 * une adresse à "Chicoutimi" ne contredit pas un titre "Chicoutimi-Nord",
 * Google Maps ne fait simplement pas la différence.
 */
function memeSecteur_(a, b) {
  var x = cleFile_(a), y = cleFile_(b);
  return x === y || x.indexOf(y) === 0 || y.indexOf(x) === 0;
}

/**
 * Le référent est le premier mot-clé de Correspondances qui apparaît
 * dans la description. "Premier" compte : "PHOENIX 1086984, pièce au
 * magasin Tanguay" est un dossier Phoenix.
 */
function trouverReferent_(descNorm, referents) {
  var meilleur = null, meilleurePosition = -1;
  for (var i = 0; i < referents.length; i++) {
    var position = descNorm.indexOf(referents[i].motCle);
    if (position === -1) { continue; }
    if (!meilleur || position < meilleurePosition) {
      meilleur = referents[i];
      meilleurePosition = position;
    }
  }
  return meilleur;
}

/**
 * Numéro de bon de travail : le premier numéro des deux premières
 * lignes de la description qui n'est pas un téléphone. Reconnaît les
 * formes mv2026166, CS037237, SO-3699428, 10680074-001, 1024348.
 */
function trouverNumeroBon_(description) {
  var debut = String(description || '').split('\n').slice(0, 2).join(' ')
    .replace(/\(?\d{3}\)?[\s\-+.]?\d{3}[\s\-+.]?\d{4}/g, ' ');

  var m = debut.match(/\b(mv\s?\d{4,}|cs\s?\d{4,}|so-?\d{4,}|\d{5,9}(?:-\d{1,3})?)\b/i);
  return m ? m[1].replace(/\s+/g, '').toUpperCase() : '';
}

/**
 * Les deux premiers numéros de téléphone de la description, remis sous
 * la forme 418-555-1234.
 */
function trouverTelephones_(description) {
  var re = /\(?(\d{3})\)?[\s\-+.]?(\d{3})[\s\-+.]?(\d{4})(?!\d)/g;
  var trouves = [], m;
  var texte = String(description || '');
  while ((m = re.exec(texte)) !== null && trouves.length < 2) {
    var numero = m[1] + '-' + m[2] + '-' + m[3];
    if (trouves.indexOf(numero) === -1) { trouves.push(numero); }
  }
  return trouves.join(' / ');
}

/**
 * Technicien voulu pour ce rendez-vous, si la description le dit. On
 * reste prudent, pour ne pas prendre une signature ("merci Marc") ou le
 * prénom d'un client pour une consigne. Le nom est retenu seulement si :
 *   - il est seul sur sa ligne ;
 *   - ou la ligne dit "pour marc" ;
 *   - ou il termine une ligne qui parle de pièces à l'entrepôt.
 */
function trouverTechnicien_(description, techniciens) {
  var lignes = String(description || '').split('\n');

  for (var i = 0; i < lignes.length; i++) {
    var ligne = normaliser_(lignes[i]);
    if (!ligne) { continue; }

    for (var t = 0; t < techniciens.length; t++) {
      var nom = normaliser_(techniciens[t]);
      if (!nom) { continue; }

      var seul = (ligne === nom);
      var pour = (ligne.indexOf('pour ' + nom) !== -1);
      var finDeLignePieces = (ligne.indexOf('entrep') !== -1 &&
                              ligne.lastIndexOf(nom) !== -1 &&
                              ligne.lastIndexOf(nom) === ligne.length - nom.length);

      if (seul || pour || finDeLignePieces) { return techniciens[t]; }
    }
  }
  return '';
}

/**
 * Résume l'état d'un dossier à partir des notes habituelles de la
 * description. Plusieurs états peuvent se cumuler.
 */
function trouverEtat_(descNorm) {
  var etats = [];

  // "lm 23-11", "lm  13*10", "LM 06-07" : on garde le dernier message laissé.
  var reLm = /\blm\s*(?:dimanche|lundi|mardi|mercredi|jeudi|vendredi|samedi)?\s*(\d{1,2})\s*[-+*\/]\s*(\d{1,2})/g;
  var m, dernier = null;
  while ((m = reLm.exec(descNorm)) !== null) { dernier = m; }
  if (dernier) { etats.push('Message laissé ' + dernier[1] + '-' + dernier[2]); }

  if (/cancell|annul/.test(descNorm)) { etats.push('Annulé par le client'); }
  if (/apres les fetes|en janvier|debut (de )?janvier|au printemps/.test(descNorm)) { etats.push('Reporté'); }
  if (/attend(re|ons)? (la |les |l'autre |que )?(piece|le tout)|piece[s]? (a venir|en commande)|manque une piece/.test(descNorm)) {
    etats.push('Attente pièce');
  }
  if (/rendue?s? (a l')?entre?pot/.test(descNorm)) { etats.push('Pièce à l\'entrepôt'); }
  if (/felix/.test(descNorm)) { etats.push('Félix'); }

  return etats.join(' | ');
}

function uneLigne_(texte, longueurMax) {
  var t = String(texte || '').replace(/\s*\n\s*/g, ' / ').replace(/\s+/g, ' ').trim();
  return t.length > longueurMax ? t.substring(0, longueurMax) + '…' : t;
}