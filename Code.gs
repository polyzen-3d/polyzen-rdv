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
      data.nom, data.email, (function() { var t = String(data.telephone || '').trim(); if (t && !t.startsWith('0') && t.replace(/\s/g,'').length === 9) t = '0' + t; return t; })(),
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
    if (tel && !tel.startsWith('0') && tel.replace(/\s/g,'').length === 9) tel = '0' + tel;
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
  var page   = e && e.parameter ? (e.parameter.page   || 'public') : 'public';
  var token  = e && e.parameter ? (e.parameter.token  || '')       : '';
  var action = e && e.parameter ? (e.parameter.action || '')       : '';
  var id     = e && e.parameter ? (e.parameter.id     || '')       : '';

  // ── ROUTE STOCK QR ──
  if (action === 'stock') {
    return HtmlService.createHtmlOutput(getPageStock(id))
      .setTitle('Stock POLYZEN 3D')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  if (action === 'getBobine') {
    var bobine = getBobineStock(id);
    return ContentService.createTextOutput(JSON.stringify(bobine))
      .setMimeType(ContentService.MimeType.JSON);
  }

  if (action === 'deduireStock') {
    var poids = e.parameter.poids || '0';
    var pin   = e.parameter.pin   || '';
    var result = deduireStockQR(id, parseFloat(poids), pin);
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  }
  if (action === 'verifierPin') {
  var pin = e.parameter.pin || '';
  var result = verifierPinEtGenererToken(pin);
  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
  }
  if (action === 'getBobines') {
    var listeBobines = getListeBobines();
    return ContentService.createTextOutput(JSON.stringify(listeBobines))
      .setMimeType(ContentService.MimeType.JSON);
  }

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
// ============================================
// STOCK QR — LECTURE ET DEDUCTION
// ============================================

function getPinStock() {
  try {
    var ss = getSS_RDV();
    var config = ss.getSheetByName('Config');
    if (!config) return '1234';
    var data = config.getDataRange().getValues();
    for (var i = 0; i < data.length; i++) {
      if (String(data[i][0]).trim() === 'pin_stock' || String(data[i][0]).trim() === 'pinStock') {
        return String(data[i][1]).trim();
      }
    }
    return '1234';
  } catch(e) {
    return '1234';
  }
}

function getBobineStock(id) {
  try {
    if (!id) return { ok: false, erreur: 'ID manquant' };
    var ss = getSS_RDV();
    var sheet = ss.getSheetByName('Stock');
    if (!sheet) return { ok: false, erreur: 'Onglet Stock introuvable' };
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === id.trim()) {
        return {
          ok: true,
          idx: i,
          id:           String(data[i][0]),
          nom:          String(data[i][1]),
          categorie:    String(data[i][2]),
          type:         String(data[i][3]),
          marque:       String(data[i][4]),
          couleur:      String(data[i][6]),
          codeHex:      String(data[i][7]),
          emplacement:  String(data[i][8]),
          poidsNeuf:    parseFloat(data[i][11]) || 1000,
          poidsRestant: parseFloat(data[i][12]) || 0,
          seuil:        parseFloat(data[i][13]) || 0,
          statut:       String(data[i][18] || 'Actif')
        };
      }
    }
    return { ok: false, erreur: 'Bobine introuvable : ' + id };
  } catch(e) {
    return { ok: false, erreur: e.toString() };
  }
}

function deduireStockQR(id, poids, pin) {
  try {
    var pinAttendu = getPinStock();
    // On accepte le PIN direct OU le token généré
    var tokenValide = Utilities.base64Encode('PZ_STOCK:' + pinAttendu + ':' + new Date().toDateString());
    var pinOk = (String(pin).trim() === String(pinAttendu).trim()) || (pin === tokenValide);
    
    if (!pinOk) return { ok: false, erreur: 'Session expirée ou PIN incorrect' };
    
    var ss = getSS_RDV();
    var sheet = ss.getSheetByName('Stock');
    var data = sheet.getDataRange().getValues();
    
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === id.trim()) {
        var poidsActuel = parseFloat(data[i][12]) || 0;
        var nouveauPoids = Math.max(0, poidsActuel - poids);
        
        // Mise à jour de la cellule (Ligne i+1, Colonne 13 pour 'M')
        sheet.getRange(i + 1, 13).setValue(nouveauPoids);
        
        // Log dans l'historique
        var histo = ss.getSheetByName('Historique Stock') || ss.insertSheet('Historique Stock');
        if (histo.getLastRow() === 0) {
          histo.appendRow(['Date','ID','Nom','Usage (g)','Restant (g)']);
        }
        histo.appendRow([new Date(), id, data[i][1], poids, nouveauPoids]);

        return { ok: true, nom: data[i][1], poidsApres: nouveauPoids.toFixed(1), pct: Math.round((nouveauPoids / data[i][11]) * 100) };
      }
    }
    return { ok: false, erreur: 'Bobine non trouvée' };
  } catch(e) { return { ok: false, erreur: e.toString() }; }
}

function getListeBobines() {
  try {
    var ss = getSS_RDV();
    var sheet = ss.getSheetByName('Stock');
    if (!sheet) return [];
    var data = sheet.getDataRange().getValues();
    var liste = [];
    for (var i = 1; i < data.length; i++) {
      var statut = String(data[i][18] || 'Actif').toLowerCase();
      if (statut === 'archive') continue;
      var poids = parseFloat(data[i][12]) || 0;
      if (poids <= 0) continue;
      liste.push({
        id:     String(data[i][0]),
        nom:    String(data[i][1]),
        type:   String(data[i][3]),
        marque: String(data[i][4]),
        couleur:String(data[i][6]),
        codeHex:String(data[i][7]),
        poids:  poids
      });
    }
    return liste;
  } catch(e) { return []; }
}

function getPageStock(id) {
  var appUrl = ScriptApp.getService().getUrl();
  return '<!DOCTYPE html><html><head>' +
    '<meta charset="UTF-8">' +
    '<meta name="viewport" content="width=device-width,initial-scale=1,maximum-scale=1">' +
    '<title>Stock POLYZEN 3D</title>' +
    '<style>' +
    '*{box-sizing:border-box;margin:0;padding:0}' +
    'body{font-family:Arial,sans-serif;background:#f5f5f5;min-height:100vh}' +
    '.header{background:linear-gradient(135deg,#7c3aed,#5b21b6);padding:16px 20px;text-align:center}' +
    '.header h1{color:white;font-size:18px;font-weight:700}' +
    '.header p{color:rgba(255,255,255,0.8);font-size:12px;margin-top:4px}' +
    '.container{padding:16px;max-width:420px;margin:0 auto}' +
    '.card{background:white;border-radius:12px;padding:16px;margin-bottom:14px;box-shadow:0 2px 8px rgba(0,0,0,0.08)}' +
    '.card-titre{font-size:11px;font-weight:700;color:#7c3aed;text-transform:uppercase;letter-spacing:1px;margin-bottom:10px}' +
    '.bobine-nom{font-size:20px;font-weight:800;color:#333;margin-bottom:4px}' +
    '.bobine-type{font-size:13px;color:#666;margin-bottom:10px}' +
    '.couleur-dot{display:inline-block;width:16px;height:16px;border-radius:4px;border:1px solid #ddd;vertical-align:middle;margin-right:6px}' +
    '.poids-bar{height:10px;background:#e0e0e0;border-radius:5px;overflow:hidden;margin:8px 0}' +
    '.poids-bar-fill{height:100%;border-radius:5px;transition:width .3s}' +
    '.poids-info{display:flex;justify-content:space-between;font-size:12px;color:#666}' +
    '.poids-restant{font-size:24px;font-weight:800;margin:6px 0}' +
    'label{display:block;font-size:11px;font-weight:700;color:#666;text-transform:uppercase;margin-bottom:6px}' +
    'input{width:100%;padding:12px 14px;border:2px solid #ddd;border-radius:10px;font-size:16px;outline:none;margin-bottom:12px}' +
    'input:focus{border-color:#7c3aed}' +
    '.pin-grid{display:grid;grid-template-columns:repeat(4,1fr);gap:8px;margin-bottom:12px}' +
    '.pin-char{width:100%;aspect-ratio:1;border:2px solid #ddd;border-radius:10px;font-size:20px;font-weight:700;text-align:center;background:white;cursor:pointer;display:flex;align-items:center;justify-content:center}' +
    '.pin-char.filled{border-color:#7c3aed;background:#f3e8ff}' +
    '.btn{width:100%;padding:14px;border:none;border-radius:10px;font-size:16px;font-weight:700;cursor:pointer;margin-bottom:8px}' +
    '.btn-primary{background:#7c3aed;color:white}' +
    '.btn-primary:active{opacity:0.85}' +
    '.btn-secondary{background:#f0f0f0;color:#666}' +
    '.alert{padding:12px 14px;border-radius:8px;font-size:13px;margin-bottom:12px;display:none}' +
    '.alert.show{display:block}' +
    '.alert-success{background:#d1fae5;color:#065f46;border:1px solid #6ee7b7}' +
    '.alert-error{background:#fee2e2;color:#991b1b;border:1px solid #fca5a5}' +
    '.alert-info{background:#e0e7ff;color:#3730a3;border:1px solid #a5b4fc}' +
    '.loading{text-align:center;padding:30px;color:#999}' +
    '.keypad{display:grid;grid-template-columns:repeat(3,1fr);gap:8px;margin-bottom:12px}' +
    '.key{padding:16px;border:1px solid #ddd;border-radius:10px;font-size:20px;font-weight:700;text-align:center;background:white;cursor:pointer;user-select:none}' +
    '.key:active{background:#f3e8ff;border-color:#7c3aed}' +
    '.key-del{background:#fff5f5;border-color:#fca5a5;color:#E74C3C}' +
    '.key-ok{background:#f3e8ff;border-color:#7c3aed;color:#7c3aed}' +
    '.tag{display:inline-block;padding:3px 10px;border-radius:12px;font-size:11px;font-weight:700}' +
    '</style></head><body>' +
    '<div class="header">' +
      '<h1>&#x1F4E6; POLYZEN 3D</h1>' +
      '<p>Gestionnaire de stock atelier</p>' +
    '</div>' +
    '<div class="container">' +
      '<div id="zone-contenu"><div class="loading">Chargement...</div></div>' +
    '</div>' +
    '<script>' +
    'var APP_URL = "' + appUrl + '";' +
    'var STOCK_ID = "' + id + '";' +
    'var pinSaisi = "";' +
    'var pinValide = false;' +
    'var bobineData = null;' +
    '' +
    'function init() {' +
'  afficherSaisiePin();' +
'}' +
    'function afficherSaisiePin() {' +
    '  var html = \'<div class="card">\' +' +
    '    \'<div class="card-titre">Code PIN atelier</div>\' +' +
    '    \'<p style="font-size:13px;color:#666;margin-bottom:16px">Entrez votre code PIN pour acceder au stock</p>\' +' +
    '    \'<div class="pin-grid" id="pin-affichage">\' +' +
    '    \'<div class="pin-char" id="p0"></div>\' +' +
    '    \'<div class="pin-char" id="p1"></div>\' +' +
    '    \'<div class="pin-char" id="p2"></div>\' +' +
    '    \'<div class="pin-char" id="p3"></div>\' +' +
    '    \'</div>\' +' +
    '    \'<div id="pin-alert" class="alert"></div>\' +' +
    '    \'<div class="keypad">\' +' +
    '    [1,2,3,4,5,6,7,8,9,"","0","del"].map(function(k) {' +
    '      if (k === "") return \'<div></div>\';' +
    '      if (k === "del") return \'<div class="key key-del" onclick="keyDel()">&#x232B;</div>\';' +
    '      return \'<div class="key" onclick="keyPin(\' + k + \')">\' + k + \'</div>\';' +
    '    }).join("") +' +
    '    \'</div>\' +' +
'    \'<button class="btn btn-primary" style="margin-top:8px" onclick="validerPin()">Valider</button>\' +' +
'  \'</div>\';' +
    '  document.getElementById("zone-contenu").innerHTML = html;' +
    '}' +
    '' +
    'function keyPin(n) {' +
'  if (pinSaisi.length >= 4) return;' +
'  pinSaisi += String(n);' +
'  majAffichagePin();' +
'}' +
    'function keyDel() {' +
    '  pinSaisi = pinSaisi.slice(0,-1);' +
    '  majAffichagePin();' +
    '}' +
    '' +
    'function majAffichagePin() {' +
    '  for (var i = 0; i < 4; i++) {' +
    '    var el = document.getElementById("p" + i);' +
    '    if (!el) return;' +
    '    el.textContent = i < pinSaisi.length ? "●" : "";' +
    '    el.className = "pin-char" + (i < pinSaisi.length ? " filled" : "");' +
    '  }' +
    '}' +
    '' +
    'function validerPin() {' +
'  if (pinSaisi.length < 4) {' +
'    var al = document.getElementById("pin-alert");' +
'    if(al){al.textContent="Entrez 4 chiffres";al.className="alert alert-error show";}' +
'    return;' +
'  }' +
'  var al = document.getElementById("pin-alert");' +
'  if (al) { al.textContent = "Verification..."; al.className = "alert alert-info show"; }' +
'  fetch(APP_URL + "?action=verifierPin&pin=" + encodeURIComponent(pinSaisi))' +
'    .then(function(r) { return r.json(); })' +
'    .then(function(d) {' +
'      if (!d.ok) {' +
'        var al2 = document.getElementById("pin-alert");' +
'        if (al2) { al2.textContent = "PIN incorrect. Reessayez."; al2.className = "alert alert-error show"; }' +
'        pinSaisi = ""; majAffichagePin(); return;' +
'      }' +
'      localStorage.setItem("pz_pin_val", d.token);' +
'      pinValide = true;' +
'      if (STOCK_ID) chargerBobine();' +
'      else afficherAccueilStock();' +
'    })' +
'    .catch(function() {' +
'      var al2 = document.getElementById("pin-alert");' +
'      if (al2) { al2.textContent = "Erreur reseau."; al2.className = "alert alert-error show"; }' +
'      pinSaisi = ""; majAffichagePin();' +
'    });' +
'}' +
    '' +
    'function afficherAccueilStock() {' +
'  var html = \'<div class="card">\' +' +
'    \'<div class="card-titre">&#x2705; PIN valide</div>\' +' +
'    \'<p style="font-size:13px;color:#333;margin-bottom:12px">Scannez le QR code ou saisissez un ID manuellement.</p>\' +' +
'  \'</div>\' +' +
'  \'<div class="card">\' +' +
'    \'<div class="card-titre">Choisir une bobine</div>\' +' +
'    \'<div id="liste-bobines-zone"><div style="text-align:center;padding:16px;color:#999;font-size:13px">Chargement...</div></div>\' +' +
'    \'<button class="btn btn-primary" style="margin-top:8px" onclick="chargerBobineSelectionnee()">&#x1F50D; Voir cette bobine</button>\' +' +
'  \'</div>\' +' +
'  \'<div class="card">\' +' +
'    \'<div class="card-titre">Deduction rapide</div>\' +' +
'    \'<label>Identifiant bobine</label>\' +' +
'    \'<input type="text" id="rapide-id" placeholder="STK-001" style="width:100%;padding:10px;border:2px solid #ddd;border-radius:8px;font-size:15px;margin:8px 0 10px;outline:none">\' +' +
'    \'<label>Poids utilise (g)</label>\' +' +
'    \'<input type="number" id="rapide-poids" placeholder="Ex: 45" min="1" step="0.1" inputmode="decimal" style="width:100%;padding:10px;border:2px solid #ddd;border-radius:8px;font-size:15px;margin:8px 0 12px;outline:none">\' +' +
'    \'<div id="rapide-alerte" class="alert"></div>\' +' +
'    \'<button class="btn btn-primary" onclick="deductionRapide()">&#x2705; Deduire du stock</button>\' +' +
'  \'</div>\';' +
'  document.getElementById("zone-contenu").innerHTML = html;' +
'  chargerListeBobines();' +
'}' +
'' +
'var toutesLesBobines = [];' +
'' +
'function chargerListeBobines() {' +
'  fetch(APP_URL + "?action=getBobines")' +
'    .then(function(r) { return r.json(); })' +
'    .then(function(liste) {' +
'      toutesLesBobines = liste;' +
'      afficherSelectBobines(liste);' +
'    })' +
'    .catch(function() {' +
'      var z = document.getElementById("liste-bobines-zone");' +
'      if (z) z.innerHTML = \'<div style="color:#E74C3C;font-size:13px">Erreur chargement</div>\';' +
'    });' +
'}' +
'' +
'function afficherSelectBobines(liste) {' +
'  var z = document.getElementById("liste-bobines-zone");' +
'  if (!z) return;' +
'  if (!liste || !liste.length) { z.innerHTML = \'<div style="color:#999;font-size:13px">Aucune bobine disponible</div>\'; return; }' +
'  var types = {}; liste.forEach(function(b) { types[b.type] = true; });' +
'  var marques = {}; liste.forEach(function(b) { if(b.marque) marques[b.marque] = true; });' +
'  var html = \'<div style="display:flex;gap:8px;margin-bottom:10px">\' +' +
'    \'<select id="filtre-type" onchange="filtrerBobines()" style="flex:1;padding:8px;border:1px solid #ddd;border-radius:8px;font-size:13px">\' +' +
'    \'<option value="">Tous types</option>\' +' +
'    Object.keys(types).sort().map(function(t) { return \'<option value="\' + t + \'">\' + t + \'</option>\'; }).join("") +' +
'    \'</select>\' +' +
'    \'<select id="filtre-marque" onchange="filtrerBobines()" style="flex:1;padding:8px;border:1px solid #ddd;border-radius:8px;font-size:13px">\' +' +
'    \'<option value="">Toutes marques</option>\' +' +
'    Object.keys(marques).sort().map(function(m) { return \'<option value="\' + m + \'">\' + m + \'</option>\'; }).join("") +' +
'    \'</select>\' +' +
'  \'</div>\' +' +
'  \'<select id="select-bobine" size="5" style="width:100%;border:2px solid #ddd;border-radius:8px;font-size:12px;padding:4px">\' +' +
'  liste.map(function(b) {' +
'    return \'<option value="\' + b.id + \'">\' + b.id + \' | \' + b.type + \' \' + b.couleur + \' (\' + b.poids + \'g)\' + (b.marque ? \' — \' + b.marque : \'\') + \'</option>\';' +
'  }).join("") +' +
'  \'</select>\';' +
'  z.innerHTML = html;' +
'}' +
'' +
'function filtrerBobines() {' +
'  var type = document.getElementById("filtre-type").value;' +
'  var marque = document.getElementById("filtre-marque").value;' +
'  var filtered = toutesLesBobines.filter(function(b) {' +
'    return (!type || b.type === type) && (!marque || b.marque === marque);' +
'  });' +
'  var sel = document.getElementById("select-bobine");' +
'  if (!sel) return;' +
'  sel.innerHTML = filtered.map(function(b) {' +
'    return \'<option value="\' + b.id + \'">\' + b.id + \' | \' + b.type + \' \' + b.couleur + \' (\' + b.poids + \'g)\' + (b.marque ? \' — \' + b.marque : \'\') + \'</option>\';' +
'  }).join("");' +
'}' +
'' +
'function chargerBobineSelectionnee() {' +
'  var sel = document.getElementById("select-bobine");' +
'  if (!sel || !sel.value) { alert("Selectionnez une bobine dans la liste"); return; }' +
'  STOCK_ID = sel.value;' +
'  chargerBobine();' +
'}' +
'' +
'function chargerBobineManuellement() {' +
'  var id = document.getElementById("saisie-id").value.trim().toUpperCase();' +
'  if (!id) { alert("Entrez un identifiant de bobine"); return; }' +
'  STOCK_ID = id;' +
'  chargerBobine();' +
'}' +
'' +
'function deductionRapide() {' +
'  var id = document.getElementById("rapide-id").value.trim().toUpperCase();' +
'  var poids = parseFloat(document.getElementById("rapide-poids").value);' +
'  var al = document.getElementById("rapide-alerte");' +
'  if (!id) { al.textContent = "Entrez un identifiant de bobine"; al.className = "alert alert-error show"; return; }' +
'  if (!poids || poids <= 0) { al.textContent = "Entrez un poids valide"; al.className = "alert alert-error show"; return; }' +
'  al.textContent = "Mise a jour en cours..."; al.className = "alert alert-info show";' +
'  var token = localStorage.getItem("pz_pin_val") || "";' +
'  fetch(APP_URL + "?action=deduireStock&id=" + encodeURIComponent(id) + "&poids=" + poids + "&pin=" + encodeURIComponent(token))' +
'    .then(function(r) { return r.json(); })' +
'    .then(function(d) {' +
'      if (d.ok) {' +
'        var pct = d.pct || 0;' +
'        var barColor = pct > 50 ? "#0F9D58" : pct > 20 ? "#E67E22" : "#E74C3C";' +
'        document.getElementById("zone-contenu").innerHTML = \'<div class="card" style="text-align:center;padding:30px">\' +' +
'          \'<div style="font-size:48px;margin-bottom:12px">&#x2705;</div>\' +' +
'          \'<div style="font-size:18px;font-weight:700;margin-bottom:8px">Stock mis a jour !</div>\' +' +
'          \'<div style="font-size:14px;color:#666;margin-bottom:6px">\' + d.nom + \'</div>\' +' +
'          \'<div style="font-size:13px;color:#888;margin-bottom:4px">\' + poids + \'g deduits</div>\' +' +
'          \'<div style="font-size:28px;font-weight:800;color:\' + barColor + \'">\' + d.poidsApres + \'g</div>\' +' +
'          \'<div style="font-size:12px;color:#888">restant (\' + pct + \'%)</div>\' +' +
'          \'<div class="poids-bar" style="margin-top:12px"><div class="poids-bar-fill" style="width:\' + pct + "%;background:" + barColor + \'"></div></div>\' +' +
'          \'<button class="btn btn-secondary" style="margin-top:20px" onclick="afficherAccueilStock()">Nouvelle deduction</button>\' +' +
'        \'</div>\';' +
'      } else {' +
'        al.textContent = d.erreur || "Erreur inconnue"; al.className = "alert alert-error show";' +
'      }' +
'    })' +
'    .catch(function() { al.textContent = "Erreur reseau"; al.className = "alert alert-error show"; });' +
'}' +
'' +
'function chargerBobine() {' +
    '  var url = APP_URL + "?action=getBobine&id=" + encodeURIComponent(STOCK_ID);' +
    '  fetch(url).then(function(r) { return r.json(); }).then(function(d) {' +
    '    if (!d.ok) {' +
    '      document.getElementById("zone-contenu").innerHTML = \'<div class="card"><div class="alert alert-error show">\' + d.erreur + \'</div></div>\';' +
    '      return;' +
    '    }' +
    '    bobineData = d;' +
    '    afficherBobine(d);' +
    '  }).catch(function(e) {' +
    '    document.getElementById("zone-contenu").innerHTML = \'<div class="card"><div class="alert alert-error show">Erreur reseau</div></div>\';' +
    '  });' +
    '}' +
    '' +
    'function afficherBobine(d) {' +
    '  var pct = d.poidsNeuf > 0 ? Math.round((d.poidsRestant / d.poidsNeuf) * 100) : 0;' +
    '  var barColor = pct > 50 ? "#0F9D58" : pct > 20 ? "#E67E22" : "#E74C3C";' +
    '  var html = \'<div class="card">\' +' +
    '    \'<div class="card-titre">Bobine identifiee</div>\' +' +
    '    \'<div class="bobine-nom">\' + d.nom + \'</div>\' +' +
    '    \'<div class="bobine-type">\' +' +
    '      \'<span class="couleur-dot" style="background:\' + d.codeHex + \'"></span>\' +' +
    '      d.type + (d.couleur ? " · " + d.couleur : "") +' +
    '    \'</div>\' +' +
    '    (d.emplacement ? \'<div style="font-size:12px;color:#7c3aed;font-weight:600;margin-bottom:8px">&#x1F4CD; \' + d.emplacement + \'</div>\' : "") +' +
    '    \'<div class="poids-bar"><div class="poids-bar-fill" style="width:\' + pct + "%;background:" + barColor + \'"></div></div>\' +' +
    '    \'<div class="poids-info"><span>\' + d.poidsRestant + \'g restant</span><span>\' + pct + \'%</span></div>\' +' +
    '    \'<div class="poids-restant" style="color:\' + barColor + \'">\' + d.poidsRestant + \'g</div>\' +' +
    '  \'</div>\' +' +
    '    \'<div class="card">\' +' +
    '    \'<div class="card-titre">Poids utilise</div>\' +' +
    '    \'<div style="background:#f3e8ff;border-radius:8px;padding:10px 14px;margin-bottom:12px;font-size:14px;font-weight:700;color:#7c3aed">\' + d.type + (d.couleur ? " · " + d.couleur : "") + \'</div>\' +' +
    '    \'<div id="alerte-deduction" class="alert"></div>\' +' +
    '    \'<label>Grammes utilises pour cette impression</label>\' +' +
    '    \'<input type="number" id="poids-input" placeholder="Ex: 45" min="1" max="\' + d.poidsRestant + \'" step="0.1" inputmode="decimal" oninput="majApercu()">\' +' +
    '    \'<div style="display:grid;grid-template-columns:repeat(4,1fr);gap:8px;margin-bottom:12px">\' +' +
'    \'<button class="btn btn-secondary" style="padding:10px;font-size:14px" onclick="setPoids(5)">+5g</button>\' +' +
'    \'<button class="btn btn-secondary" style="padding:10px;font-size:14px" onclick="setPoids(10)">+10g</button>\' +' +
'    \'<button class="btn btn-secondary" style="padding:10px;font-size:14px" onclick="setPoids(20)">+20g</button>\' +' +
'    \'<button class="btn btn-secondary" style="padding:10px;font-size:14px" onclick="setPoids(50)">+50g</button>\' +' +
'    \'</div>\' +' +
'    \'<div id="apercu-deduction" style="display:none;background:#f0fdf4;border:1px solid #d1fae5;border-radius:8px;padding:10px;margin-bottom:12px;font-size:13px;text-align:center;color:#065f46"></div>\' +' +
'    \'<button class="btn btn-primary" onclick="confirmerDeduction()">&#x2705; Deduire du stock</button>\' +' +
'    \'<button class="btn btn-secondary" onclick="afficherAccueilStock()">&#x2190; Retour</button>\' +' +
'  \'</div>\';' +
    '  document.getElementById("zone-contenu").innerHTML = html;' +
    '  setTimeout(function() { var i = document.getElementById("poids-input"); if(i) i.focus(); }, 300);' +
    '}' +
    '' +
    'function majApercu() {' +
'  var poids = parseFloat(document.getElementById("poids-input").value) || 0;' +
'  var apercu = document.getElementById("apercu-deduction");' +
'  if (!apercu) return;' +
'  if (poids > 0 && bobineData) {' +
'    var restant = Math.max(0, bobineData.poidsRestant - poids);' +
'    var pct = Math.round((restant / bobineData.poidsNeuf) * 100);' +
'    apercu.style.display = "block";' +
'    apercu.textContent = "Apres deduction : " + restant + "g restant (" + pct + "%)";' +
'  } else {' +
'    apercu.style.display = "none";' +
'  }' +
'}' +
'' +
    'function confirmerDeduction() {' +
    '  var poids = parseFloat(document.getElementById("poids-input").value);' +
    '  var al = document.getElementById("alerte-deduction");' +
    '  if (!poids || poids <= 0) {' +
    '    al.textContent = "Entrez un poids valide en grammes";' +
    '    al.className = "alert alert-error show"; return;' +
    '  }' +
    '  if (bobineData && poids > bobineData.poidsRestant) {' +
    '    al.textContent = "Poids superieur au stock restant (" + bobineData.poidsRestant + "g)";' +
    '    al.className = "alert alert-error show"; return;' +
    '  }' +
    '  al.textContent = "Mise a jour en cours...";' +
    '  al.className = "alert alert-info show";' +
    '  var url = APP_URL + "?action=deduireStock&id=" + encodeURIComponent(STOCK_ID) +' +
    '    "&poids=" + poids + "&pin=" + encodeURIComponent(localStorage.getItem("pz_pin_val") || "");' +
    '  fetch(url).then(function(r) { return r.json(); }).then(function(d) {' +
    '    if (d.ok) {' +
    '      var pct = d.pct || 0;' +
    '      var barColor = pct > 50 ? "#0F9D58" : pct > 20 ? "#E67E22" : "#E74C3C";' +
    '      document.getElementById("zone-contenu").innerHTML = \'<div class="card" style="text-align:center;padding:30px">\' +' +
    '        \'<div style="font-size:48px;margin-bottom:12px">&#x2705;</div>\' +' +
    '        \'<div style="font-size:18px;font-weight:700;color:#333;margin-bottom:8px">Stock mis a jour !</div>\' +' +
    '        \'<div style="font-size:14px;color:#666;margin-bottom:16px">\' + d.nom + \'</div>\' +' +
    '        \'<div style="font-size:13px;color:#888;margin-bottom:4px">\' + poids + \'g deduits</div>\' +' +
    '        \'<div style="font-size:28px;font-weight:800;color:\' + barColor + \'">\' + d.poidsApres + \'g</div>\' +' +
    '        \'<div style="font-size:12px;color:#888">restant (\' + pct + \'%)</div>\' +' +
    '        \'<div class="poids-bar" style="margin-top:12px"><div class="poids-bar-fill" style="width:\' + pct + "%;background:" + barColor + \'"></div></div>\' +' +
    '      \'</div>\';' +
    '    } else {' +
    '      var al2 = document.getElementById("alerte-deduction");' +
    '      if (al2) { al2.textContent = d.erreur || "Erreur inconnue"; al2.className = "alert alert-error show"; }' +
    '    }' +
    '  }).catch(function() {' +
    '    var al2 = document.getElementById("alerte-deduction");' +
    '    if (al2) { al2.textContent = "Erreur reseau"; al2.className = "alert alert-error show"; }' +
    '  });' +
    '}' +
    '' +
    'init();' +
    '<\/script></body></html>';
}
function verifierPinEtGenererToken(pin) {
  try {
    var pinAttendu = getPinStock();
    if (String(pin).trim() !== String(pinAttendu).trim()) {
      return { ok: false, erreur: 'PIN incorrect' };
    }
    var token = Utilities.base64Encode('PZ_STOCK:' + pinAttendu + ':' + new Date().toDateString());
    return { ok: true, token: token };
  } catch(e) {
    return { ok: false, erreur: e.toString() };
  }
}