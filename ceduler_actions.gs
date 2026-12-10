/**
 * CÉDULER — ACTIONS UTILISATEUR
 *
 * 1. enregistrerFichePremierContact : sauvegarde la fiche uniforme dans le
 *    calendrier d'attente après le 1er appel (sans déplacer chez un tech).
 * 2. cedulerRdvChoisi : place le RDV sur la journée cochée (Marc ou Christian)
 *    avec avertissement si la capacité est dépassée, en conservant le bon PDF.
 * 3. renvoyerRdvEnFile : retourne un RDV cédulé vers la file d'attente.
 * 4. imprimerListeRdv : aperçu paysage des colonnes A à K de TBD - RDV.
 *
 * Dépend de config.gs, import.gs, file_attente.gs et ceduler.gs.
 */

// ---------------------------------------------------------------------------
// 1. ENREGISTRER LA FICHE APRÈS LE 1ER CONTACT (SANS DÉPLACER CHEZ UN TECH)
// ---------------------------------------------------------------------------

function enregistrerFichePremierContact() {
  var ss = SpreadsheetApp.getActive();
  var ui = SpreadsheetApp.getUi();
  var tz = ss.getSpreadsheetTimeZone();

  var plages = {
    choix: ss.getRangeByName(PLAGE_CEDULER_CHOIX),
    fiche: ss.getRangeByName(PLAGE_CEDULER_FICHE),
    duree: ss.getRangeByName(PLAGE_CEDULER_DUREE)
  };
  if (!plages.choix || !plages.fiche) {
    alerte('L\'onglet "' + SHEET_TBD_CEDULER + '" est incomplet : une plage nommée manque.');
    return;
  }

  var choix = String(plages.choix.getValue() || '').trim();
  if (!choix) { alerte('Choisis d\'abord un client dans la liste (case B4).'); return; }

  var rdv = trouverRdvFile_(ss, choix);
  if (!rdv) {
    alerte('Ce rendez-vous n\'est plus dans la file. Lance "Tout synchroniser", puis recommence.');
    return;
  }

  var correspondances = lireCorrespondances_(ss);
  if (!correspondances) { return; }

  var calSource = calendrierParNom_(rdv.calendrier);
  if (!calSource) { alerte('Calendrier "' + rdv.calendrier + '" introuvable avec ce compte.'); return; }

  var evenementApi = trouverEvenementApiParUid_(calSource.getId(), rdv.id);
  if (!evenementApi) {
    alerte('L\'événement n\'est plus dans "' + rdv.calendrier + '". Lance "Tout synchroniser".');
    return;
  }

  var champs = fusionnerChampsFiche_(plages.fiche.getValues(), evenementApi);
  var fiche = construireFicheUniforme_(champs, {
    code: codeDuSecteur_(champs.secteur, correspondances)
  });

  var reponse = ui.alert(
    'Enregistrer la fiche (1er contact) ?',
    fiche.titre + '\n\n' +
    (champs.travail ? 'Travail : ' + champs.travail + '\n' : '') +
    (champs.notes ? 'Note : ' + champs.notes + '\n' : '') + '\n' +
    'La fiche sera enregistrée dans "' + rdv.calendrier + '" et le dossier passera ' +
    'dans les rendez-vous prêts à céduler.',
    ui.ButtonSet.OK_CANCEL
  );
  if (reponse !== ui.Button.OK) { return; }

  try {
    var corrections = {
      summary: fiche.titre,
      description: fiche.description
    };
    if (champs.adresse) { corrections.location = champs.adresse; }
    Calendar.Events.patch(corrections, calSource.getId(), evenementApi.id);
  } catch (e) {
    alerte('Impossible de mettre à jour la fiche au calendrier.\n\n' + e);
    return;
  }

  reinitialiserFormulaireCeduler_(ss, plages);

  var horodatage = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');
  actualiserPremierContactDansFile_(ss, rdv.id, champs, fiche.titre, correspondances, horodatage);
  journaliserActionCeduler_(ss, tz, '1er contact', '', '', champs.client, 'Fiche enregistrée dans ' + rdv.calendrier);

  ui.alert(
    'Fiche enregistrée',
    fiche.titre + '\n\nLa fiche est enregistrée dans "' + rdv.calendrier + '" et le client est maintenant prêt à céduler.',
    ui.ButtonSet.OK
  );
}

function actualiserPremierContactDansFile_(ss, idEvenement, champs, nouveauTitre, correspondances, horodatage) {
  var feuille = ss.getSheetByName(SHEET_FILE);
  if (!feuille || feuille.getLastRow() < 2) { return; }

  var range = feuille.getDataRange();
  var valeurs = range.getValues();
  var entetes = valeurs[0].map(function (h) { return String(h || '').trim(); });
  function idx(nom) { return entetes.indexOf(nom); }

  var cId      = idx('ID événement');
  var cZone    = idx('Zone');
  var cSecteur = idx('Secteur');
  var cClient  = idx('Client');
  var cRef     = idx('Référent');
  var cBon     = idx('No de bon');
  var cType    = idx('Type');
  var cTel     = idx('Téléphone');
  var cAdr     = idx('Adresse');
  var cNote    = idx('Note');
  var cTitre   = idx('Titre au calendrier');
  var cStatut  = idx('Statut');
  var cPret    = idx('Prêt');
  var cChoix   = idx('Choix');
  var cMaj     = idx('Mis à jour');
  var cBonPdf  = idx('Bon PDF');
  if (cId === -1) { return; }

  var zoneTrouvee = '';
  if (champs.secteur && correspondances && correspondances.secteurs) {
    var cible = cleFile_(champs.secteur);
    for (var code in correspondances.secteurs) {
      if (cleFile_(correspondances.secteurs[code].secteur) === cible) {
        zoneTrouvee = correspondances.secteurs[code].zone || '';
        break;
      }
    }
  }

  for (var r = 1; r < valeurs.length; r++) {
    if (String(valeurs[r][cId]).trim() !== idEvenement) { continue; }

    var estSuivi = normaliser_(champs.type).indexOf('suivi') === 0;
    var resumeNote = [champs.travail, champs.notes].filter(Boolean).join(' · ');
    var aBonPdf = (cBonPdf === -1) || (String(valeurs[r][cBonPdf]).trim() !== 'NON');

    if (cZone !== -1 && zoneTrouvee)       { valeurs[r][cZone] = zoneTrouvee; }
    if (cSecteur !== -1 && champs.secteur) { valeurs[r][cSecteur] = champs.secteur; }
    if (cClient !== -1 && champs.client)   { valeurs[r][cClient] = champs.client; }
    if (cRef !== -1 && champs.referent)    { valeurs[r][cRef] = champs.referent; }
    if (cBon !== -1 && champs.bon)         { valeurs[r][cBon] = champs.bon; }
    if (cType !== -1)                      { valeurs[r][cType] = estSuivi ? 'Suivi' : 'Appel'; }
    if (cTel !== -1 && champs.telephones)  { valeurs[r][cTel] = champs.telephones; }
    if (cAdr !== -1 && champs.adresse)     { valeurs[r][cAdr] = champs.adresse; }
    if (cNote !== -1 && resumeNote)        { valeurs[r][cNote] = resumeNote; }
    if (cTitre !== -1 && nouveauTitre)     { valeurs[r][cTitre] = nouveauTitre; }
    if (cStatut !== -1)                    { valeurs[r][cStatut] = STATUT_PRET; }
    if (cPret !== -1)                      { valeurs[r][cPret] = aBonPdf ? 'OUI' : 'NON'; }
    if (cChoix !== -1) {
      valeurs[r][cChoix] = [champs.client, champs.secteur, champs.bon].filter(Boolean).join(' · ');
    }
    if (cMaj !== -1)                       { valeurs[r][cMaj] = horodatage; }
    break;
  }

  range.setValues(valeurs);
}

// ---------------------------------------------------------------------------
// 2. CÉDULER LE RENDEZ-VOUS CHOISI (AVEC AVERTISSEMENT DE CAPACITÉ)
// ---------------------------------------------------------------------------

function cedulerRdvChoisi() {
  var ss = SpreadsheetApp.getActive();
  var ui = SpreadsheetApp.getUi();
  var tz = ss.getSpreadsheetTimeZone();

  var plages = {
    choix: ss.getRangeByName(PLAGE_CEDULER_CHOIX),
    fiche: ss.getRangeByName(PLAGE_CEDULER_FICHE),
    duree: ss.getRangeByName(PLAGE_CEDULER_DUREE)
  };
  if (!plages.choix || !plages.fiche) {
    alerte('L\'onglet "' + SHEET_TBD_CEDULER + '" est incomplet : une plage nommée manque.');
    return;
  }

  var choix = String(plages.choix.getValue() || '').trim();
  if (!choix) { alerte('Choisis d\'abord un client dans la liste (case B4).'); return; }

  var choixJour = lireDateEtTechCoches_(ss, tz);
  if (choixJour === 'MULTIPLE') {
    alerte('Plusieurs dates sont cochées. Laisse une seule case cochée avant de céduler.');
    return;
  }
  if (!choixJour) {
    alerte('Coche d\'abord une journée dans la colonne de Marc ou de Christian (section 3).');
    return;
  }

  var rdv = trouverRdvFile_(ss, choix);
  if (!rdv) {
    alerte('Ce rendez-vous n\'est plus dans la file. Lance "Tout synchroniser", puis recommence.');
    return;
  }

  var correspondances = lireCorrespondances_(ss);
  if (!correspondances) { return; }

  var calSource = calendrierParNom_(rdv.calendrier);
  if (!calSource) { alerte('Calendrier source "' + rdv.calendrier + '" introuvable.'); return; }

  var calTech = calendrierDuTechnicien_(ss, choixJour.technicien);
  if (!calTech) { alerte('Calendrier du technicien "' + choixJour.technicien + '" introuvable.'); return; }

  var evenementApi = trouverEvenementApiParUid_(calSource.getId(), rdv.id);
  if (!evenementApi) {
    alerte('L\'événement n\'est plus dans "' + rdv.calendrier + '". Lance "Tout synchroniser".');
    return;
  }

  var champs = fusionnerChampsFiche_(plages.fiche.getValues(), evenementApi);
  var fiche = construireFicheUniforme_(champs, {
    code: codeDuSecteur_(champs.secteur, correspondances)
  });

  var dureeMin = Number(plages.duree ? plages.duree.getValue() : DUREE_RDV_DEFAUT) || DUREE_RDV_DEFAUT;
  var cap = infosCapaciteJournee_(ss, choixJour.cleJour);
  var avertissementCapacite = '';
  if (cap) {
    if (cap.etat === ETAT_CONGE) {
      avertissementCapacite = '⚠️ ATTENTION : ' + choixJour.technicien + ' est indiqué en CONGÉ cette journée-là.\n\n';
    } else if (cap.minLibres < dureeMin) {
      var depassement = dureeMin - Math.max(0, cap.minLibres);
      avertissementCapacite =
        '⚠️ ATTENTION : CAPACITÉ DE LA JOURNÉE DÉPASSÉE\n' +
        'Il ne reste que ' + Math.max(0, cap.minLibres) + ' min libres pour ' + choixJour.technicien +
        ' (' + cap.affichage + '), alors que ce RDV dure ' + dureeMin + ' min ' +
        '(dépassement d\'environ ' + depassement + ' min sans compter le trajet).\n\n';
    }
  }

  var dateLisible = JOURS_COURTS[choixJour.date.getDay()] + ' ' +
                    choixJour.date.getDate() + ' ' + MOIS_COURTS[choixJour.date.getMonth()];
  var reponse = ui.alert(
    avertissementCapacite ? '⚠️ Confirmer malgré le dépassement ?' : 'Céduler ce rendez-vous ?',
    avertissementCapacite +
    fiche.titre + '\n' +
    'Technicien : ' + choixJour.technicien + ' · ' + dateLisible + ' (' + dureeMin + ' min)\n' +
    (champs.adresse ? 'Adresse : ' + champs.adresse + '\n' : '') + '\n' +
    'L\'événement (avec son bon PDF) sera déplacé vers l\'agenda de ' + choixJour.technicien + '.',
    ui.ButtonSet.OK_CANCEL
  );
  if (reponse !== ui.Button.OK) { return; }

  var creneau = trouverCreneauLibreJournee_(calTech, choixJour.date, dureeMin, tz);
  var dateCle = Utilities.formatDate(choixJour.date, tz, 'yyyy-MM-dd');
  var dateHeureRdv = Utilities.formatDate(creneau.debut, tz, 'yyyy-MM-dd HH:mm');

  try {
    // Déplace l'événement d'un agenda à l'autre pour conserver le bon PDF joint
    var deplace = Calendar.Events.move(calSource.getId(), evenementApi.id, calTech.getId());
    var patchBody = {
      summary: fiche.titre,
      description: fiche.description,
      start: { dateTime: creneau.debut.toISOString(), timeZone: tz },
      end:   { dateTime: creneau.fin.toISOString(), timeZone: tz }
    };
    if (champs.adresse) { patchBody.location = champs.adresse; }
    Calendar.Events.patch(patchBody, calTech.getId(), deplace.id);
  } catch (e) {
    alerte('Impossible de déplacer le rendez-vous vers "' + calTech.getName() + '".\n\n' + e);
    return;
  }

  reinitialiserFormulaireCeduler_(ss, plages);

  actualiserApresModification_(ss, {
    idEvenement: rdv.id,
    action: 'cedule',
    technicien: choixJour.technicien,
    dateCle: dateCle,
    titre: fiche.titre,
    calendrierDest: calTech.getName(),
    dateHeureRdv: dateHeureRdv
  });

  journaliserActionCeduler_(
    ss, tz, 'Cédulé', choixJour.technicien, dateCle, champs.client,
    fiche.titre + ' (' + dureeMin + ' min)' + (avertissementCapacite ? ' [capacité dépassée]' : '')
  );

  ui.alert(
    'Rendez-vous cédulé',
    fiche.titre + '\nPlacé chez ' + choixJour.technicien + ' le ' + dateLisible +
    ' à ' + Utilities.formatDate(creneau.debut, tz, 'HH:mm') + '.',
    ui.ButtonSet.OK
  );
}

// ---------------------------------------------------------------------------
// 3. RETOURNER UN RDV CÉDULÉ À LA FILE D'ATTENTE
// ---------------------------------------------------------------------------

function renvoyerRdvEnFile() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(SHEET_FILE);
  if (!sh || sh.getLastRow() < 2) {
    alerte('Aucun rendez-vous trouvé dans "' + SHEET_FILE + '".');
    return;
  }

  var vals = sh.getDataRange().getDisplayValues();
  var h = vals[0].map(function (x) { return String(x || '').trim(); });
  var cStatut  = h.indexOf('Statut');
  var cClient  = h.indexOf('Client');
  var cSecteur = h.indexOf('Secteur');
  var cBon     = h.indexOf('No de bon');
  var cTech    = h.indexOf('Technicien');
  var cDate    = h.indexOf('Date du RDV');
  var cId      = h.indexOf('ID événement');
  var cCal     = h.indexOf('Calendrier');
  var cType    = h.indexOf('Type');

  var cedules = [];
  for (var r = 1; r < vals.length; r++) {
    if (String(vals[r][cStatut]).trim() !== STATUT_CEDULE) { continue; }
    cedules.push({
      id: vals[r][cId],
      client: vals[r][cClient],
      secteur: vals[r][cSecteur],
      bon: vals[r][cBon],
      tech: vals[r][cTech],
      date: vals[r][cDate],
      cal: vals[r][cCal],
      type: vals[r][cType]
    });
  }

  if (!cedules.length) {
    alerte('Aucun rendez-vous actuellement cédulé à retourner en file.');
    return;
  }

  var optionsHtml = '';
  for (var i = 0; i < cedules.length; i++) {
    var item = cedules[i];
    var label = item.date + ' · ' + item.tech + ' — ' + item.client +
                (item.secteur ? ' (' + item.secteur + ')' : '') +
                (item.bon ? ' [' + item.bon + ']' : '');
    var defautCal = (normaliser_(item.type) === 'suivi') ? 'pièces' : 'nYOLAINE cedule';
    optionsHtml += '<option value="' + echapperHtml_(item.id) + '" data-cal="' + echapperHtml_(defautCal) + '">' +
                   echapperHtml_(label) + '</option>';
  }

  var html = '<!DOCTYPE html><html><head><meta charset="utf-8"><style>' +
    'body{font-family:Arial,sans-serif;font-size:13px;color:#111;padding:14px;margin:0}' +
    'label{display:block;font-weight:bold;margin:10px 0 4px}' +
    'select,input,textarea{width:100%;box-sizing:border-box;padding:7px;border:1px solid #cbd5e1;border-radius:5px;font-family:Arial,sans-serif;font-size:13px}' +
    'textarea{height:64px;resize:vertical}' +
    '.btns{display:flex;justify-content:flex-end;gap:8px;margin-top:16px}' +
    'button{padding:8px 14px;border:none;border-radius:5px;font-weight:bold;cursor:pointer}' +
    '.ok{background:#1155cc;color:#fff}.cancel{background:#e2e8f0;color:#111}' +
    '</style></head><body>' +
    '<label>Rendez-vous cédulé à retourner :</label>' +
    '<select id="rdv" onchange="majCal()">' + optionsHtml + '</select>' +
    '<label>Raison du retour en file :</label>' +
    '<select id="raison">' +
    '<option value="Reporté par le client">Reporté par le client</option>' +
    '<option value="Annulation client">Annulation client</option>' +
    '<option value="Attente pièce">Attente pièce</option>' +
    '<option value="Autre suivi">Autre suivi</option>' +
    '</select>' +
    '<label>Calendrier de destination :</label>' +
    '<select id="dest">' +
    '<option value="nYOLAINE cedule">nYOLAINE cedule (Appels)</option>' +
    '<option value="pièces">pièces (Suivis)</option>' +
    '</select>' +
    '<label>Note à ajouter au dossier :</label>' +
    '<textarea id="note" placeholder="Ex. Client absent, rappeler semaine prochaine..."></textarea>' +
    '<div class="btns">' +
    '<button class="cancel" onclick="google.script.host.close()">Annuler</button>' +
    '<button class="ok" id="btnOk" onclick="valider()">Retourner à la file</button>' +
    '</div>' +
    '<script>' +
    'function majCal(){var s=document.getElementById("rdv");var c=s.options[s.selectedIndex].getAttribute("data-cal");if(c)document.getElementById("dest").value=c;}' +
    'majCal();' +
    'function valider(){var b=document.getElementById("btnOk");b.disabled=true;b.textContent="Déplacement...";' +
    'google.script.run.withSuccessHandler(function(msg){alert(msg);google.script.host.close();})' +
    '.withFailureHandler(function(err){alert(err.message||err);b.disabled=false;b.textContent="Retourner à la file";})' +
    '.executerRetourEnFile({id:document.getElementById("rdv").value,raison:document.getElementById("raison").value,dest:document.getElementById("dest").value,note:document.getElementById("note").value});}' +
    '</script></body></html>';

  SpreadsheetApp.getUi().showModalDialog(
    HtmlService.createHtmlOutput(html).setWidth(480).setHeight(370),
    'Retourner un rendez-vous à la file'
  );
}

function executerRetourEnFile(params) {
  var ss = SpreadsheetApp.getActive();
  var tz = ss.getSpreadsheetTimeZone();
  var rdv = trouverRdvFileParId_(ss, params.id);
  if (!rdv) { throw new Error('Rendez-vous introuvable dans "À céduler".'); }

  var calTech = calendrierParNom_(rdv.calendrier);
  var calDest = calendrierParNom_(params.dest);
  if (!calTech || !calDest) { throw new Error('Calendrier source ou destination introuvable.'); }

  var evenementApi = trouverEvenementApiParUid_(calTech.getId(), rdv.id);
  if (!evenementApi) { throw new Error('Événement introuvable dans "' + rdv.calendrier + '".'); }

  var aujourdhui = new Date();
  var stamp = Utilities.formatDate(aujourdhui, tz, 'dd-MM');
  var noteTexte = [stamp, params.raison, String(params.note || '').trim()].filter(Boolean).join(' · ');

  var descActuelle = String(evenementApi.description || '');
  var nouvelleDesc = descActuelle;
  if (/NOTE\s*:/i.test(descActuelle)) {
    nouvelleDesc = descActuelle.replace(/(NOTE\s*:\s*)/i, '$1' + echapperHtml_(noteTexte) + ' / ');
  } else {
    nouvelleDesc = echapperHtml_(noteTexte) + (descActuelle ? '<br><br>' + descActuelle : '');
  }

  var dateCleTech = rdv.dateRdv ? String(rdv.dateRdv).substring(0, 10) : '';
  var debutFile = new Date(aujourdhui.getFullYear(), aujourdhui.getMonth(), aujourdhui.getDate(), 8, 0, 0);
  var finFile   = new Date(aujourdhui.getFullYear(), aujourdhui.getMonth(), aujourdhui.getDate(), 9, 0, 0);

  var deplace = Calendar.Events.move(calTech.getId(), evenementApi.id, calDest.getId());
  Calendar.Events.patch({
    description: nouvelleDesc,
    start: { dateTime: debutFile.toISOString(), timeZone: tz },
    end:   { dateTime: finFile.toISOString(), timeZone: tz }
  }, calDest.getId(), deplace.id);

  actualiserApresModification_(ss, {
    idEvenement: rdv.id,
    action: 'retour_file',
    technicien: rdv.technicien,
    dateCle: dateCleTech,
    raison: params.raison,
    noteAjoutee: noteTexte,
    calendrierDest: calDest.getName()
  });

  journaliserActionCeduler_(
    ss, tz, 'Retour file', rdv.technicien, dateCleTech, rdv.client,
    params.raison + ' -> ' + calDest.getName()
  );

  return 'Le rendez-vous de ' + rdv.client + ' a été retourné dans "' + calDest.getName() + '".';
}

// ---------------------------------------------------------------------------
// 4. IMPRESSION PROPRE DE LA LISTE TBD - RDV (COLONNES A À K)
// ---------------------------------------------------------------------------

function imprimerListeRdv() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName('TBD - RDV');
  if (!sh) { alerte('Onglet "TBD - RDV" introuvable.'); return; }

  var vals = sh.getDataRange().getDisplayValues();
  var titreVue = String(vals[0][0] || 'Liste des rendez-vous').trim();
  var resumeListe = (vals[8] && vals[8][0]) ? String(vals[8][0]).trim() : '';

  var filtres = [];
  var fLabels = [[0, 'Vue'], [3, 'Recherche'], [4, 'Zone'], [6, 'Secteur'], [8, 'Type'], [10, 'Référent'], [11, 'Tech']];
  for (var f = 0; f < fLabels.length; f++) {
    var v = (vals[7] && vals[7][fLabels[f][0]]) ? String(vals[7][fLabels[f][0]]).trim() : '';
    if (v && v !== 'Tous' && v !== 'Toutes') { filtres.push(fLabels[f][1] + ' : ' + v); }
  }

  // Colonnes A (0) à K (10), en ignorant J (9 = lien "Agenda")
  var cols = [0, 1, 2, 3, 4, 5, 6, 7, 8, 10];
  var entetes = vals[9] || [];
  var lignesHtml = '';
  var nb = 0;

  for (var r = 10; r < vals.length; r++) {
    if (!String(vals[r][3] || '').trim()) { continue; }
    nb++;
    lignesHtml += '<tr>';
    for (var c = 0; c < cols.length; c++) {
      lignesHtml += '<td>' + echapperHtml_(vals[r][cols[c]]) + '</td>';
    }
    lignesHtml += '</tr>';
  }

  if (!nb) { alerte('Aucun rendez-vous affiché à imprimer avec les filtres actuels.'); return; }

  var theadHtml = '<tr>';
  for (var h = 0; h < cols.length; h++) {
    theadHtml += '<th>' + echapperHtml_(entetes[cols[h]]) + '</th>';
  }
  theadHtml += '</tr>';

  var tz = ss.getSpreadsheetTimeZone();
  var dateImpression = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');
  var sousTitre = (filtres.length ? filtres.join(' · ') + ' — ' : '') +
                  (resumeListe || (nb + ' RDV')) + ' · Imprimé le ' + dateImpression;

  var html = '<!DOCTYPE html><html><head><meta charset="utf-8"><style>' +
    '@page{size:landscape;margin:10mm}' +
    'body{font-family:Arial,sans-serif;color:#111;margin:0;padding:12px}' +
    '.bar{display:flex;justify-content:space-between;align-items:center;margin-bottom:10px}' +
    'h1{font-size:16px;margin:0 0 3px 0}' +
    '.sub{font-size:11px;color:#555}' +
    'button{padding:8px 16px;background:#1155cc;color:#fff;border:none;border-radius:6px;font-weight:bold;cursor:pointer}' +
    'table{width:100%;border-collapse:collapse;font-size:11px}' +
    'thead{display:table-header-group}' +
    'th{background:#f2f4f7;border:1px solid #cbd5e1;padding:5px 6px;text-align:left;white-space:nowrap}' +
    'td{border:1px solid #d9d9d9;padding:5px 6px;vertical-align:top}' +
    'tr:nth-child(even) td{background:#fafafa}' +
    '@media print{.no-print{display:none}body{padding:0}}' +
    '</style></head><body>' +
    '<div class="bar"><div><h1>' + echapperHtml_(titreVue) + '</h1>' +
    '<div class="sub">' + echapperHtml_(sousTitre) + '</div></div>' +
    '<button class="no-print" onclick="window.print()">Imprimer</button></div>' +
    '<table><thead>' + theadHtml + '</thead><tbody>' + lignesHtml + '</tbody></table>' +
    '<script>window.onload=function(){setTimeout(function(){window.print();},250);};</script>' +
    '</body></html>';

  var out = HtmlService.createHtmlOutput(html).setWidth(960).setHeight(620);
  SpreadsheetApp.getUi().showModalDialog(out, 'Aperçu avant impression (A à K)');
}

// ---------------------------------------------------------------------------
// OUTILS INTERNES (FICHE UNIFORME, HORAIRE 4 SEMAINES, CALENDRIERS)
// ---------------------------------------------------------------------------

function lireDateEtTechCoches_(ss, tz) {
  var plageDates = ss.getRangeByName(PLAGE_CEDULER_DATES);
  var plageMarc  = ss.getRangeByName(PLAGE_CEDULER_CASES_MARC);
  var plageChris = ss.getRangeByName(PLAGE_CEDULER_CASES_CHRISTIAN);
  if (!plageDates || !plageMarc || !plageChris) { return null; }

  var dates = plageDates.getValues();
  var vMarc = plageMarc.getValues();
  var vChris = plageChris.getValues();
  var selection = null;

  for (var i = 0; i < dates.length; i++) {
    if (!(dates[i][0] instanceof Date)) { continue; }
    if (vMarc[i] && vMarc[i][0] === true) {
      if (selection) { return 'MULTIPLE'; }
      selection = { date: dates[i][0], technicien: 'Marc' };
    }
    if (vChris[i] && vChris[i][0] === true) {
      if (selection) { return 'MULTIPLE'; }
      selection = { date: dates[i][0], technicien: 'Christian' };
    }
  }

  if (!selection) { return null; }
  selection.cleJour = Utilities.formatDate(selection.date, tz, 'yyyy-MM-dd') + '|' + selection.technicien;
  return selection;
}

function infosCapaciteJournee_(ss, cleJour) {
  var sh = ss.getSheetByName(SHEET_JOURNEES);
  if (!sh || sh.getLastRow() < 2) { return null; }
  var vals = sh.getDataRange().getValues();
  var h = vals[0].map(function (x) { return String(x || '').trim(); });
  var cCle = h.indexOf('Clé');
  var cEtat = h.indexOf('État');
  var cMinLibres = h.indexOf('Min libres');
  var cAff = h.indexOf('Affichage');
  if (cCle === -1) { return null; }

  for (var r = 1; r < vals.length; r++) {
    if (String(vals[r][cCle]).trim() === cleJour) {
      return {
        etat: cEtat !== -1 ? String(vals[r][cEtat]).trim() : '',
        minLibres: cMinLibres !== -1 ? Number(vals[r][cMinLibres]) || 0 : 0,
        affichage: cAff !== -1 ? String(vals[r][cAff]).trim() : ''
      };
    }
  }
  return null;
}

function trouverCreneauLibreJournee_(calTech, dateJour, dureeMin, tz) {
  var debutJour = new Date(dateJour.getFullYear(), dateJour.getMonth(), dateJour.getDate(), 8, 0, 0);
  var finJour   = new Date(dateJour.getFullYear(), dateJour.getMonth(), dateJour.getDate(), 18, 0, 0);
  var events = calTech.getEvents(debutJour, finJour);

  var curseur = debutJour.getTime();
  for (var i = 0; i < events.length; i++) {
    if (events[i].isAllDayEvent()) { continue; }
    var eDebut = events[i].getStartTime().getTime();
    var eFin   = events[i].getEndTime().getTime();
    if (eFin > curseur) { curseur = eFin + 15 * 60000; }
  }
  var debut = new Date(curseur);
  var fin = new Date(curseur + dureeMin * 60000);
  return { debut: debut, fin: fin };
}

function fusionnerChampsFiche_(valeursPlage, evenementApi) {
  var champs = lireFicheAInscrire_(valeursPlage);
  var preced = extraireFicheExistante_(evenementApi.description || '');
  if (!champs.saisiClient && preced.client)         { champs.client = preced.client; }
  if (!champs.saisiAdresse && evenementApi.location) { champs.adresse = champs.adresse || evenementApi.location; }
  if (!champs.saisiTelephones && preced.telephones) { champs.telephones = preced.telephones; }
  if (!champs.saisiType && preced.type)             { champs.type = preced.type; }
  if (!champs.travail && preced.travail)            { champs.travail = preced.travail; }
  if (!champs.notes && preced.notes)                { champs.notes = preced.notes; }
  if (!champs.saisiReferent && preced.referent)     { champs.referent = preced.referent; }
  if (!champs.saisiBon && preced.bon)               { champs.bon = preced.bon; }
  if (!champs.saisiTags) {
    champs.tags = preced.tags || extraireTagsEvenement_(evenementApi.summary, evenementApi.description);
  }
  return champs;
}

function lireFicheAInscrire_(valeurs) {
  var bruts = {};
  for (var i = 0; i < valeurs.length; i++) {
    var cle = normaliser_(valeurs[i][0]);
    if (!cle) { continue; }
    var detecte = String(valeurs[i][1] || '').trim();
    var saisi   = String(valeurs[i][valeurs[i].length - 1] || '').trim();
    bruts[cle] = { detecte: detecte, saisi: saisi, valeur: saisi || detecte };
  }
  function v(cle) { return bruts[cle] ? bruts[cle].valeur : ''; }
  function s(cle) { return bruts[cle] ? bruts[cle].saisi  : ''; }

  return {
    client:          v('nom du client'),
    secteur:         v('secteur'),
    adresse:         v('adresse'),
    telephones:      v('telephones'),
    type:            v('type'),
    travail:         v('travail a faire'),
    notes:           v('notes pour le technicien'),
    referent:        v('referent'),
    bon:             v('no de bon'),
    tags:            v('tags'),
    saisiClient:     s('nom du client'),
    saisiAdresse:    s('adresse'),
    saisiTelephones: s('telephones'),
    saisiType:       s('type'),
    saisiReferent:   s('referent'),
    saisiBon:        s('no de bon'),
    saisiTags:       s('tags')
  };
}

function extraireFicheExistante_(description) {
  var texte = texteDescription_(description);
  var lignes = texte.split('\n');
  var res = { client: '', telephones: '', type: '', travail: '', notes: '', referent: '', bon: '', tags: '' };

  for (var i = 0; i < lignes.length; i++) {
    var m = lignes[i].match(/^\s*([A-ZÉÈÊÀÂÎÔÛÇ\s]+?)\s*:\s*(.*)$/i);
    if (!m) { continue; }
    var cle = normaliser_(m[1]);
    var val = m[2].trim();
    if (cle === 'client')    { res.client = val; }
    if (cle === 'telephone') { res.telephones = val; }
    if (cle === 'type')      { res.type = val; }
    if (cle === 'travail')   { res.travail = val; }
    if (cle === 'note')      { res.notes = val; }
    if (cle === 'referent')  { res.referent = val; }
    if (cle === 'bon')       { res.bon = val; }
    if (cle === 'tags')      { res.tags = val; }
  }
  return res;
}

function construireFicheUniforme_(champs, contexte) {
  var estSuivi = normaliser_(champs.type).indexOf('suivi') === 0;
  var titre = (contexte.code ? contexte.code + ' / ' : '') + champs.client + (estSuivi ? ' [SUIVI]' : '');

  function ligne(etiquette, valeur) { return etiquette + ' : ' + echapperHtml_(valeur); }

  var lignes = [
    ligne('CLIENT', champs.client),
    ligne('TÉLÉPHONE', champs.telephones),
    ligne('TYPE', estSuivi ? "Suivi d'installation" : 'Appel de service'),
    ligne('TRAVAIL', champs.travail),
    ligne('NOTE', champs.notes || ''),
    '',
    ligne('RÉFÉRENT', champs.referent),
    ligne('BON', champs.bon),
    '',
    ligne('TAGS', tagsUniformes_(champs.tags, estSuivi))
  ];

  return { titre: titre, description: lignes.join('<br>') };
}

function tagsUniformes_(tagsBruts, estSuivi) {
  var liste = [];
  var morceaux = String(tagsBruts || '').split(/[\s,;]+/);
  for (var i = 0; i < morceaux.length; i++) {
    var t = morceaux[i].trim().toUpperCase();
    if (!t) { continue; }
    if (t.charAt(0) !== '#') { t = '#' + t.replace(/^\[|\]$/g, ''); }
    if (liste.indexOf(t) === -1) { liste.push(t); }
  }
  if (estSuivi && liste.indexOf('#SUIVI') === -1) { liste.unshift('#SUIVI'); }
  return liste.join(' ');
}

function extraireTagsEvenement_(titre, description) {
  var texte = String(titre || '') + ' ' + texteDescription_(description);
  var matches = texte.match(/#[A-Z0-9ÉÈÊÀÂÎÔÛÇ_-]+/gi) || [];
  var vus = [];
  for (var i = 0; i < matches.length; i++) {
    var tag = matches[i].toUpperCase();
    if (vus.indexOf(tag) === -1) { vus.push(tag); }
  }
  return vus.join(' ');
}

function codeDuSecteur_(secteur, correspondances) {
  if (!secteur || !correspondances || !correspondances.secteurs) { return ''; }
  var cible = cleFile_(secteur);
  for (var code in correspondances.secteurs) {
    if (cleFile_(correspondances.secteurs[code].secteur) === cible) {
      return code.toUpperCase();
    }
  }
  return '';
}

function reinitialiserFormulaireCeduler_(ss, plages) {
  decoucherPlageCases_(ss.getRangeByName(PLAGE_CEDULER_CASES_MARC));
  decoucherPlageCases_(ss.getRangeByName(PLAGE_CEDULER_CASES_CHRISTIAN));
  if (plages.fiche) {
    plages.fiche.offset(0, 3, plages.fiche.getNumRows(), 1).clearContent();
  }
  if (plages.duree) { plages.duree.setValue(DUREE_RDV_DEFAUT); }
  if (plages.choix) { plages.choix.clearContent(); }
}

function trouverRdvFile_(ss, choix) {
  var feuille = ss.getSheetByName(SHEET_FILE);
  if (!feuille || feuille.getLastRow() < 2) { return null; }
  var vals = feuille.getDataRange().getDisplayValues();
  var h = vals[0].map(function (x) { return String(x || '').trim(); });
  var cChoix = h.indexOf('Choix');
  var cId    = h.indexOf('ID événement');
  var cCal   = h.indexOf('Calendrier');
  if (cChoix === -1 || cId === -1 || cCal === -1) { return null; }

  for (var r = 1; r < vals.length; r++) {
    if (String(vals[r][cChoix]).trim() === choix) {
      return { id: vals[r][cId], calendrier: vals[r][cCal] };
    }
  }
  return null;
}

function trouverRdvFileParId_(ss, idEvenement) {
  var feuille = ss.getSheetByName(SHEET_FILE);
  if (!feuille || feuille.getLastRow() < 2) { return null; }
  var vals = feuille.getDataRange().getDisplayValues();
  var h = vals[0].map(function (x) { return String(x || '').trim(); });
  var cId     = h.indexOf('ID événement');
  var cCal    = h.indexOf('Calendrier');
  var cClient = h.indexOf('Client');
  var cTech   = h.indexOf('Technicien');
  var cDate   = h.indexOf('Date du RDV');
  if (cId === -1) { return null; }

  for (var r = 1; r < vals.length; r++) {
    if (String(vals[r][cId]).trim() === idEvenement) {
      return {
        id: vals[r][cId],
        calendrier: cCal !== -1 ? vals[r][cCal] : '',
        client: cClient !== -1 ? vals[r][cClient] : '',
        technicien: cTech !== -1 ? vals[r][cTech] : '',
        dateRdv: cDate !== -1 ? vals[r][cDate] : ''
      };
    }
  }
  return null;
}

function calendrierParNom_(nom) {
  var cible = normaliser_(nom);
  var cals = CalendarApp.getAllCalendars();
  for (var i = 0; i < cals.length; i++) {
    if (normaliser_(cals[i].getName()) === cible) { return cals[i]; }
  }
  return null;
}

function calendrierDuTechnicien_(ss, nomTech) {
  var nomCal = nomCalendrierTechnicien_(ss, nomTech);
  return nomCal ? calendrierParNom_(nomCal) : null;
}

function trouverEvenementApiParUid_(calId, uid) {
  try {
    var trouves = Calendar.Events.list(calId, { iCalUID: uid, maxResults: 5 });
    return (trouves.items && trouves.items.length) ? trouves.items[0] : null;
  } catch (e) {
    return null;
  }
}

function journaliserActionCeduler_(ss, tz, action, tech, dateCle, client, detail) {
  var shJournal = ss.getSheetByName('Journal');
  if (!shJournal) { return; }
  var maintenant = new Date();
  var nbCols = Math.max(12, shJournal.getLastColumn());
  var ligne = new Array(nbCols);
  for (var i = 0; i < nbCols; i++) { ligne[i] = ''; }
  ligne[0]  = Utilities.formatDate(maintenant, tz, 'yyyy-MM-dd HH:mm:ss');
  ligne[1]  = action;
  ligne[2]  = tech;
  ligne[3]  = dateCle;
  ligne[4]  = client;
  ligne[11] = detail;
  shJournal.appendRow(ligne);
}

function echapperHtml_(texte) {
  return String(texte || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}