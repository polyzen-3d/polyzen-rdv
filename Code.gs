// ============================================
// CONFIGURATION POLYZEN RDV
// ============================================
var CONFIG_RDV = {
  // Agendas
  agendaPolyzen:    'polyzen.3d64@gmail.com',
  agendaDJ:         'mike.fendeez@gmail.com',

  // Notifications
  emailPro:         'contact@polyzen3d.fr',
  nomPro:           'Mickaël — POLYZEN 3D',

  // Adresse récupération (confidentielle — mail confirmation uniquement)
  adresseRecup:     '175 Chemin du Vergé, 64520 Sames',

  // Disponibilités publiques
  heureDebut:       9,   // 9h
  heureFin:         17,  // 17h
  joursOuvres:      [1,2,3,4,5], // Lundi=1 ... Vendredi=5

  // Durées en minutes par type
  dureeVisio:       30,
  dureeChezClient:  30,
  dureeRecup:       15,

  // Google Sheet
  spreadsheetId:    '1L88Etu8golrDtEjAdnN3-_zvXwV1zW0cquj01Uw34Zs',

  // Secret session dashboard
  sessionSecret:    'PZ_RDV_SECRET_2026'
};

// ============================================
// UTILITAIRES
// ============================================

function getSS_RDV() {
  return SpreadsheetApp.openById(CONFIG_RDV.spreadsheetId);
}

function genererToken() {
  return Utilities.base64Encode('admin:' + CONFIG_RDV.sessionSecret + ':' + new Date().toDateString());
}

function verifierToken(token) {
  if (!token) return false;
  return token === Utilities.base64Encode('admin:' + CONFIG_RDV.sessionSecret + ':' + new Date().toDateString());
}

function formatDateFR(date) {
  if (!date) return '';
  var d = new Date(date);
  var jours = ['Dimanche','Lundi','Mardi','Mercredi','Jeudi','Vendredi','Samedi'];
  var mois  = ['janvier','fevrier','mars','avril','mai','juin','juillet','aout','septembre','octobre','novembre','decembre'];
  return jours[d.getDay()] + ' ' + d.getDate() + ' ' + mois[d.getMonth()] + ' ' + d.getFullYear();
}

function formatHeureFR(date) {
  var d = new Date(date);
  return String(d.getHours()).padStart(2,'0') + 'h' + String(d.getMinutes()).padStart(2,'0');
}

// Labels de type RDV — texte pur (sujets mail) et HTML (corps mail)
function getTypeLabelTexte(typeRdv) {
  if (typeRdv === 'visio')  return 'Visio';
  if (typeRdv === 'client') return 'Chez le client';
  return 'Recuperation / Depot';
}

function getTypeLabelHTML(typeRdv) {
  if (typeRdv === 'visio')  return '&#x1F5A5;&#xFE0F; Visio';
  if (typeRdv === 'client') return '&#x1F697; Chez le client';
  return '&#x1F4E6; Recuperation / Depot';
}

// ============================================
// LECTURE DES AGENDAS GOOGLE
// ============================================

function getEvenementsOccupes(dateDebut, dateFin) {
  var occupes = [];

  try {
    CalendarApp.getAllCalendars().forEach(function(cal) {
      var nom = cal.getName().toLowerCase();
      if (nom.indexOf('option de dates') !== -1) return;
      if (nom.indexOf('holidays') !== -1) return;
      if (nom.indexOf('jours fériés') !== -1) return;
      if (nom.indexOf('fête') !== -1) return;
      try {
        cal.getEvents(dateDebut, dateFin).forEach(function(ev) {
          if (ev.isAllDayEvent()) return;
          occupes.push({
            debut: ev.getStartTime().getTime(),
            fin:   ev.getEndTime().getTime(),
            titre: ev.getTitle()
          });
        });
      } catch(e) {}
    });
  } catch(e) {}

  try {
    var calDJ = CalendarApp.getCalendarById(CONFIG_RDV.agendaDJ);
    if (calDJ) {
      calDJ.getEvents(dateDebut, dateFin).forEach(function(ev) {
        if (ev.isAllDayEvent()) return;
        occupes.push({
          debut: ev.getStartTime().getTime(),
          fin:   ev.getEndTime().getTime(),
          titre: ev.getTitle()
        });
      });
    }
  } catch(e) {}

  return occupes;
}

// ============================================
// CALCUL DES CRÉNEAUX DISPONIBLES
// ============================================

function getCreneauxDisponibles(typeRdv, nbJours) {
  nbJours = nbJours || 21;
  var duree = typeRdv === 'visio'   ? CONFIG_RDV.dureeVisio :
              typeRdv === 'client'  ? CONFIG_RDV.dureeChezClient :
              CONFIG_RDV.dureeRecup;

  var maintenant = new Date();
  var dateFin    = new Date(maintenant.getTime() + nbJours * 24 * 60 * 60 * 1000);

  var occupes = getEvenementsOccupes(maintenant, dateFin);

  var creneaux = [];

  var curseur = new Date(maintenant);
  curseur.setSeconds(0, 0);
  if (curseur.getMinutes() > 0) {
    curseur.setHours(curseur.getHours() + 1);
    curseur.setMinutes(0, 0, 0);
  }

  if (curseur.getHours() >= CONFIG_RDV.heureFin) {
    curseur.setDate(curseur.getDate() + 1);
    curseur.setHours(CONFIG_RDV.heureDebut, 0, 0, 0);
  }

  if (curseur.getHours() < CONFIG_RDV.heureDebut) {
    curseur.setHours(CONFIG_RDV.heureDebut, 0, 0, 0);
  }

  while (CONFIG_RDV.joursOuvres.indexOf(curseur.getDay()) === -1) {
    curseur.setDate(curseur.getDate() + 1);
    curseur.setHours(CONFIG_RDV.heureDebut, 0, 0, 0);
  }

  while (curseur < dateFin) {
    var jour  = curseur.getDay();
    var heure = curseur.getHours();

    if (CONFIG_RDV.joursOuvres.indexOf(jour) === -1) {
      curseur.setDate(curseur.getDate() + 1);
      curseur.setHours(CONFIG_RDV.heureDebut, 0, 0, 0);
      continue;
    }

    if (heure >= CONFIG_RDV.heureFin) {
      curseur.setDate(curseur.getDate() + 1);
      curseur.setHours(CONFIG_RDV.heureDebut, 0, 0, 0);
      continue;
    }

    var finCreneau = new Date(curseur.getTime() + duree * 60 * 1000);

    var libre = true;
    for (var i = 0; i < occupes.length; i++) {
      var ev = occupes[i];
      if (curseur.getTime() < ev.fin && finCreneau.getTime() > ev.debut) {
        libre = false;
        curseur = new Date(ev.fin);
        curseur.setSeconds(0, 0);
        if (curseur.getMinutes() > 0 && curseur.getMinutes() <= 30) {
          curseur.setMinutes(30, 0, 0);
        } else if (curseur.getMinutes() > 30) {
          curseur.setHours(curseur.getHours() + 1, 0, 0, 0);
        }
        break;
      }
    }

    if (libre) {
      creneaux.push({
        debut:    curseur.getTime(),
        fin:      finCreneau.getTime(),
        debutStr: curseur.toISOString(),
        finStr:   finCreneau.toISOString(),
        label:    formatDateFR(curseur) + ' a ' + formatHeureFR(curseur)
      });
      curseur = new Date(finCreneau.getTime());
    }
  }

  return creneaux;
}

// ============================================
// SOUMISSION D'UNE DEMANDE DE RDV
// ============================================

function soumettreDemandeRDV(data) {
  try {
    var ss    = getSS_RDV();
    var sheet = ss.getSheetByName('Demandes RDV');

    if (!sheet) {
      sheet = ss.insertSheet('Demandes RDV');
      sheet.appendRow([
        'ID','Date demande','Nom','Email','Telephone',
        'Type RDV','Creneau souhaite (timestamp)','Creneau souhaite (lisible)',
        'Adresse client','Message','Statut','Reponse Mickael',
        'Extension (min)','Creneau propose par Mickael','Event Calendar ID'
      ]);
    }

    var id = 'RDV-' + new Date().getTime();
    var labelLisible = data.creneauChoisi ?
      formatDateFR(new Date(data.creneauChoisi)) + ' a ' + formatHeureFR(new Date(data.creneauChoisi)) :
      'Suggestion : ' + (data.creneauSuggere || '');

    sheet.appendRow([
      id,
      new Date().toLocaleDateString('fr-FR'),
      data.nom, data.email, data.telephone || '',
      data.typeRdv,
      data.creneauChoisi || '',
      labelLisible,
      data.adresseClient || '',
      data.message || '',
      'En attente', '', '', '', ''
    ]);

    var typeTxt = getTypeLabelTexte(data.typeRdv);
    var typeHtml = getTypeLabelHTML(data.typeRdv);

    // Mail a Mickael — sujet sans emoji unicode
    GmailApp.sendEmail(CONFIG_RDV.emailPro,
      '[POLYZEN RDV] Nouvelle demande — ' + data.nom + ' — ' + typeTxt, '', {
        name: 'POLYZEN RDV',
        htmlBody:
          '<div style="font-family:Arial,sans-serif;max-width:600px;margin:0 auto">' +
          '<div style="background:#1a73e8;color:white;padding:20px;border-radius:8px 8px 0 0">' +
          '<h2 style="margin:0">Nouvelle demande de RDV</h2></div>' +
          '<div style="background:white;border:1px solid #e0e0e0;padding:20px;border-radius:0 0 8px 8px">' +
          '<table style="width:100%;font-size:14px;border-collapse:collapse">' +
          '<tr><td style="padding:8px;color:#666;width:140px">Nom</td><td style="padding:8px;font-weight:600">' + data.nom + '</td></tr>' +
          '<tr style="background:#f8f9fa"><td style="padding:8px;color:#666">Email</td><td style="padding:8px">' + data.email + '</td></tr>' +
          '<tr><td style="padding:8px;color:#666">Telephone</td><td style="padding:8px">' + (data.telephone || '—') + '</td></tr>' +
          '<tr style="background:#f8f9fa"><td style="padding:8px;color:#666">Type RDV</td><td style="padding:8px;font-weight:600">' + typeHtml + '</td></tr>' +
          '<tr><td style="padding:8px;color:#666">Creneau</td><td style="padding:8px;color:#1a73e8;font-weight:600">' + labelLisible + '</td></tr>' +
          (data.adresseClient ? '<tr style="background:#f8f9fa"><td style="padding:8px;color:#666">Adresse</td><td style="padding:8px">' + data.adresseClient + '</td></tr>' : '') +
          (data.message ? '<tr><td style="padding:8px;color:#666">Message</td><td style="padding:8px;font-style:italic">' + data.message + '</td></tr>' : '') +
          '</table>' +
          '<div style="margin-top:20px;text-align:center">' +
          '<a href="' + ScriptApp.getService().getUrl() + '?page=dashboard&token=' + genererToken() + '" ' +
          'style="background:#1a73e8;color:white;padding:12px 28px;border-radius:8px;text-decoration:none;font-weight:600;display:inline-block">' +
          'Gerer ce RDV dans le dashboard</a></div>' +
          '</div></div>'
      }
    );

    // Mail au client
    GmailApp.sendEmail(data.email,
      'Votre demande de RDV POLYZEN 3D — Confirmation de reception', '', {
        name: CONFIG_RDV.nomPro,
        replyTo: CONFIG_RDV.emailPro,
        htmlBody:
          '<div style="font-family:Arial,sans-serif;max-width:600px;margin:0 auto">' +
          '<div style="background:#1a73e8;color:white;padding:20px;border-radius:8px 8px 0 0">' +
          '<h2 style="margin:0">Demande de RDV bien recue</h2></div>' +
          '<div style="background:white;border:1px solid #e0e0e0;padding:24px;border-radius:0 0 8px 8px">' +
          '<p>Bonjour <b>' + data.nom + '</b>,</p>' +
          '<p>Votre demande de rendez-vous a bien ete recue. Je reviens vers vous rapidement pour confirmer.</p>' +
          '<div style="background:#f8f9fa;border-left:4px solid #1a73e8;padding:16px;margin:20px 0;border-radius:4px">' +
          '<b>' + typeHtml + '</b><br>' +
          '<span style="color:#1a73e8;font-weight:600">' + labelLisible + '</span>' +
          '</div>' +
          '<p style="color:#666;font-size:13px">A tres bientot !<br><b>Mickael Fernandez — POLYZEN 3D</b><br>' +
          'Impression 3D & Gravure Laser — Sames, Pays Basque</p>' +
          '</div></div>'
      }
    );

    return { ok: true, id: id };
  } catch(e) {
    return { ok: false, erreur: e.toString() };
  }
}

// ============================================
// VALIDATION / REFUS / PROPOSITION
// ============================================

function traiterRDV(action, rowIndex, options) {
  var ss    = getSS_RDV();
  var sheet = ss.getSheetByName('Demandes RDV');
  var data  = sheet.getDataRange().getValues();
  var row   = data[rowIndex];

  var nom      = row[2];
  var email    = row[3];
  var typeRdv  = row[5];
  var creneauTs = row[6];
  var adresse  = row[8];

  var typeHtml = getTypeLabelHTML(typeRdv);
  var typeTxt  = getTypeLabelTexte(typeRdv);

  if (action === 'valider') {
    var dureeBase   = typeRdv === 'visio'  ? CONFIG_RDV.dureeVisio :
                      typeRdv === 'client' ? CONFIG_RDV.dureeChezClient : CONFIG_RDV.dureeRecup;
    var extension   = options.extension || 0;
    var dureeFinale = dureeBase + extension;
    var debut       = new Date(creneauTs || options.creneauPropose);
    var fin         = new Date(debut.getTime() + dureeFinale * 60 * 1000);

    var cal = CalendarApp.getCalendarById(CONFIG_RDV.agendaPolyzen);
    // Telephone : supprimer l'apostrophe de debut si present (format Sheets)
    var tel = String(row[4] || '').replace(/^'+/, '');
    var eventOpts = {
      description: 'RDV ' + typeTxt + ' avec ' + nom +
                   '\nEmail: ' + email +
                   (tel ? '\nTel: ' + tel : '') +
                   (adresse ? '\nAdresse: ' + adresse : '') +
                   (extension > 0 ? '\nExtension: +' + extension + ' min' : '')
    };

    if (options.bloquerSuivant) {
      cal.createEvent('Reserve (suite RDV ' + nom + ')',
        new Date(fin.getTime()),
        new Date(fin.getTime() + 30 * 60 * 1000));
    }

    var event   = cal.createEvent('RDV ' + typeTxt + ' — ' + nom, debut, fin, eventOpts);
    var eventId = event.getId();
    var meetLink = '';
    try { meetLink = event.getHangoutLink() || ''; } catch(e) {}

    sheet.getRange(rowIndex + 1, 11).setValue('Valide');
    sheet.getRange(rowIndex + 1, 13).setValue(extension);
    sheet.getRange(rowIndex + 1, 15).setValue(eventId);

    var lieuInfo = '';
    if (typeRdv === 'visio' && meetLink) {
      lieuInfo = '<div style="background:#EAF3DE;border-left:4px solid #0F9D58;padding:16px;margin:16px 0;border-radius:4px">' +
        '<b>Lien visio :</b> <a href="' + meetLink + '">' + meetLink + '</a></div>';
    } else if (typeRdv === 'recup') {
      lieuInfo = '<div style="background:#E6F1FB;border-left:4px solid #1a73e8;padding:16px;margin:16px 0;border-radius:4px">' +
        '<b>Lieu de recuperation :</b> ' + CONFIG_RDV.adresseRecup + '</div>';
    } else if (typeRdv === 'client') {
      lieuInfo = '<div style="background:#FAEEDA;border-left:4px solid #E67E22;padding:16px;margin:16px 0;border-radius:4px">' +
        '<b>Lieu :</b> A votre adresse (' + adresse + ')</div>';
    }

    GmailApp.sendEmail(email, 'RDV confirme — POLYZEN 3D — ' + formatDateFR(debut), '', {
      name: CONFIG_RDV.nomPro, replyTo: CONFIG_RDV.emailPro,
      htmlBody:
        '<div style="font-family:Arial,sans-serif;max-width:600px;margin:0 auto">' +
        '<div style="background:#0F9D58;color:white;padding:20px;border-radius:8px 8px 0 0">' +
        '<h2 style="margin:0">Votre RDV est confirme !</h2></div>' +
        '<div style="background:white;border:1px solid #e0e0e0;padding:24px;border-radius:0 0 8px 8px">' +
        '<p>Bonjour <b>' + nom + '</b>,</p>' +
        '<p>Je vous confirme notre rendez-vous :</p>' +
        '<div style="background:#f8f9fa;border-left:4px solid #0F9D58;padding:16px;margin:20px 0;border-radius:4px">' +
        '<b>' + typeHtml + '</b><br>' +
        '<span style="color:#0F9D58;font-weight:600;font-size:16px">' + formatDateFR(debut) + ' a ' + formatHeureFR(debut) + '</span><br>' +
        '<span style="color:#666;font-size:13px">Duree : ' + dureeFinale + ' minutes</span>' +
        '</div>' + lieuInfo +
        '<p style="color:#666;font-size:13px">A tres bientot !<br><b>Mickael Fernandez — POLYZEN 3D</b></p>' +
        '</div></div>'
    });
    return { ok: true, meetLink: meetLink };

  } else if (action === 'refuser') {
    sheet.getRange(rowIndex + 1, 11).setValue('Refuse');
    sheet.getRange(rowIndex + 1, 12).setValue(options.message || '');
    GmailApp.sendEmail(email, 'Concernant votre demande de RDV — POLYZEN 3D', '', {
      name: CONFIG_RDV.nomPro, replyTo: CONFIG_RDV.emailPro,
      htmlBody:
        '<div style="font-family:Arial,sans-serif;max-width:600px;margin:0 auto">' +
        '<div style="background:#E74C3C;color:white;padding:20px;border-radius:8px 8px 0 0">' +
        '<h2 style="margin:0">Concernant votre demande de RDV</h2></div>' +
        '<div style="background:white;border:1px solid #e0e0e0;padding:24px;border-radius:0 0 8px 8px">' +
        '<p>Bonjour <b>' + nom + '</b>,</p>' +
        '<p>Je suis malheureusement indisponible sur ce creneau.</p>' +
        (options.message ? '<div style="background:#f8f9fa;padding:16px;border-radius:4px;margin:16px 0"><p style="margin:0;font-style:italic">' + options.message + '</p></div>' : '') +
        '<p>N\'hesitez pas a me recontacter pour trouver un autre creneau.</p>' +
        '<p style="color:#666;font-size:13px">Cordialement,<br><b>Mickael Fernandez — POLYZEN 3D</b></p>' +
        '</div></div>'
    });
    return { ok: true };

  } else if (action === 'proposer') {
    var debutPropose = new Date(options.creneauPropose);
    sheet.getRange(rowIndex + 1, 11).setValue('Contre-proposition');
    sheet.getRange(rowIndex + 1, 14).setValue(options.creneauPropose);
    GmailApp.sendEmail(email, 'Proposition de nouveau creneau — POLYZEN 3D', '', {
      name: CONFIG_RDV.nomPro, replyTo: CONFIG_RDV.emailPro,
      htmlBody:
        '<div style="font-family:Arial,sans-serif;max-width:600px;margin:0 auto">' +
        '<div style="background:#E67E22;color:white;padding:20px;border-radius:8px 8px 0 0">' +
        '<h2 style="margin:0">Nouveau creneau propose</h2></div>' +
        '<div style="background:white;border:1px solid #e0e0e0;padding:24px;border-radius:0 0 8px 8px">' +
        '<p>Bonjour <b>' + nom + '</b>,</p>' +
        '<p>Le creneau demande n\'est pas disponible. Je vous propose :</p>' +
        '<div style="background:#FAEEDA;border-left:4px solid #E67E22;padding:16px;margin:20px 0;border-radius:4px">' +
        '<b>' + typeHtml + '</b><br>' +
        '<span style="color:#E67E22;font-weight:600;font-size:16px">' + formatDateFR(debutPropose) + ' a ' + formatHeureFR(debutPropose) + '</span>' +
        '</div>' +
        (options.message ? '<p style="font-style:italic">' + options.message + '</p>' : '') +
        '<p>Ce creneau vous convient-il ? Repondez simplement a cet email.</p>' +
        '<p style="color:#666;font-size:13px">Cordialement,<br><b>Mickael Fernandez — POLYZEN 3D</b></p>' +
        '</div></div>'
    });
    return { ok: true };
  }
  return { ok: false, erreur: 'Action inconnue' };
}

// ============================================
// RÉCUPÉRATION DES DEMANDES
// ============================================

function getDemandesRDV() {
  var ss    = getSS_RDV();
  var sheet = ss.getSheetByName('Demandes RDV');
  if (!sheet) return [];
  return sheet.getDataRange().getValues();
}

// ============================================
// POINTS D'ENTRÉE HTTP
// ============================================

function doGet(e) {
  var page  = e && e.parameter ? (e.parameter.page  || 'public') : 'public';
  var token = e && e.parameter ? (e.parameter.token || '')       : '';

  if (page === 'dashboard') {
    if (!verifierToken(token)) {
      return HtmlService.createHtmlOutput('<p style="font-family:Arial;padding:40px;color:red">Acces refuse — lien expire.</p>');
    }
    return HtmlService.createTemplateFromFile('Dashboard')
      .evaluate()
      .setTitle('POLYZEN RDV — Dashboard')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  return HtmlService.createTemplateFromFile('Public')
    .evaluate()
    .setTitle('Prendre RDV — POLYZEN 3D')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  try {
    var data   = JSON.parse(e.postData.contents);
    var action = data.action || '';
    if (action === 'getCreneaux') {
      return ContentService.createTextOutput(JSON.stringify(getCreneauxDisponibles(data.typeRdv, 21))).setMimeType(ContentService.MimeType.JSON);
    }
    if (action === 'soumettre') {
      return ContentService.createTextOutput(JSON.stringify(soumettreDemandeRDV(data))).setMimeType(ContentService.MimeType.JSON);
    }
    if (action === 'traiter') {
      return ContentService.createTextOutput(JSON.stringify(traiterRDV(data.traitement, data.rowIndex, data.options || {}))).setMimeType(ContentService.MimeType.JSON);
    }
    if (action === 'getDemandes') {
      return ContentService.createTextOutput(JSON.stringify(getDemandesRDV())).setMimeType(ContentService.MimeType.JSON);
    }
    if (action === 'bloquerCreneau') {
      return ContentService.createTextOutput(JSON.stringify(bloquerCreneau(data.debut, data.fin, data.raison))).setMimeType(ContentService.MimeType.JSON);
    }
    return ContentService.createTextOutput(JSON.stringify({ok:false,erreur:'Action inconnue'})).setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    return ContentService.createTextOutput(JSON.stringify({ok:false,erreur:err.toString()})).setMimeType(ContentService.MimeType.JSON);
  }
}

// ============================================
// BLOQUER UN CRÉNEAU MANUELLEMENT
// ============================================

function bloquerCreneau(debut, fin, raison) {
  try {
    var cal       = CalendarApp.getCalendarById(CONFIG_RDV.agendaPolyzen);
    var debutDate = new Date(debut);
    var finDate   = new Date(fin);
    var label     = 'Indisponible' + (raison ? ' — ' + raison : '');
    cal.createEvent(label, debutDate, finDate);

    var jours = ['Dimanche','Lundi','Mardi','Mercredi','Jeudi','Vendredi','Samedi'];
    var mois  = ['jan','fev','mar','avr','mai','juin','juil','aout','sep','oct','nov','dec'];
    var labelLisible = jours[debutDate.getDay()] + ' ' + debutDate.getDate() + ' ' +
                       mois[debutDate.getMonth()] + ' ' +
                       String(debutDate.getHours()).padStart(2,'0') + 'h' +
                       String(debutDate.getMinutes()).padStart(2,'0') + ' > ' +
                       String(finDate.getHours()).padStart(2,'0') + 'h' +
                       String(finDate.getMinutes()).padStart(2,'0');

    return { ok: true, label: labelLisible };
  } catch(e) {
    return { ok: false, erreur: e.toString() };
  }
}