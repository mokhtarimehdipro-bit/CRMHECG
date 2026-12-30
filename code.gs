
/**
 * CRM HECG - MOTEUR BACKEND V12.5 "PRO-COM"
 * Base de données centralisée, Intelligence Commerciale & Marketing Automation
 */

const FOLDER_ID_CV = "1vX3WhpqqLkcmZkMWw5EwzqFpQQxtl-_x";
const FOLDER_ID_COM = "1yQWMv2z_FtP8wSrc3WmidNR6uNikjuJ8";
const SENDER_EMAIL = "m.mokhtari@hecg.fr";

function getSignatureHTML() { return `<div style="margin-top:30px;"><a href="https://www.linkedin.com/in/mehdi-mokhtari-757225218" target="_blank"><img src="https://drive.google.com/uc?export=view&id=11vwuqgHIhK4uvPUIWBzuGZhs1ledNNT0" alt="Signature" style="display:block;max-width:500px;height:auto;border:none;"></a></div>`; }

function getSheetSafe_(ss, name) {
  var s = ss.getSheetByName(name) || ss.getSheetByName(name.toLowerCase()) || ss.getSheetByName(name.charAt(0).toUpperCase() + name.slice(1).toLowerCase());
  if(!s) throw new Error("Onglet introuvable : " + name); return s;
}

function createJsonResponse_(data) { return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON); }

// ==========================================
// CACHE (réduit la charge sur Sheets/quota d'exécution sous accès concurrent)
// ==========================================
/**
 * Référentiel "Personnel" : jamais écrit par l'appli (édité à la main dans le
 * classeur), lu en revanche à ~18 endroits différents à chaque requête.
 * Mise en cache 5 min sans invalidation nécessaire.
 */
function getPersonnelDataCached_(ss) {
  var cache = CacheService.getScriptCache();
  var key = 'personnel_data_v1';
  try {
    var hit = cache.get(key);
    if (hit) return JSON.parse(hit);
  } catch(e) {}
  var data = getSheetSafe_(ss, "Personnel").getDataRange().getValues();
  try { cache.put(key, JSON.stringify(data), 300); } catch(e) { console.error('cache.put failed (' + key + '): ' + e); }
  return data;
}

/**
 * Cache générique pour une réponse JSON déjà construite (createJsonResponse_).
 * Utilisé sur les endpoints de lecture les plus sollicités (dashboard, stats...)
 * pour absorber les pics d'appels concurrents. TTL volontairement court.
 */
// ── Cache v2 (nov. 2026) ─────────────────────────────────────────────────────
// CacheService limite chaque valeur à 100 Ko : l'ancien cache échouait en silence
// sur toutes les grosses réponses (stats 208 Ko, entreprises 435 Ko, offres 2,4 Mo…),
// qui étaient donc recalculées à chaque appel. Désormais :
//   - la réponse est compressée (gzip, ~8-10× sur du JSON) puis découpée en morceaux ;
//   - toutes les clés incluent une « version globale des données », incrémentée après
//     chaque action d'écriture (voir doPost) → aucune donnée périmée après une modif CRM ;
//   - durée minimale CACHE_MIN_TTL (les modifs faites directement dans le Google Sheet
//     ou par les synchros automatiques apparaissent au plus tard après ce délai).
var CACHE_MIN_TTL = 180;
var CACHE_CHUNK = 90000;

function getDataVersion_() {
  try { return CacheService.getScriptCache().get('hecg_data_version') || '0'; } catch (e) { return '0'; }
}
function bumpDataVersion_() {
  try { CacheService.getScriptCache().put('hecg_data_version', String(Date.now()), 21600); } catch (e) {}
}
function cachePutBig_(key, str, ttl) {
  var cache = CacheService.getScriptCache();
  var b64 = Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(str, 'application/json')).getBytes());
  var n = Math.ceil(b64.length / CACHE_CHUNK) || 1;
  if (n > 60) return; // > ~5 Mo compressés : on ne met pas en cache
  var map = {};
  for (var i = 0; i < n; i++) map[key + '#' + i] = b64.substr(i * CACHE_CHUNK, CACHE_CHUNK);
  map[key + '#n'] = String(n);
  cache.putAll(map, ttl);
}
function cacheGetBig_(key) {
  var cache = CacheService.getScriptCache();
  var n = parseInt(cache.get(key + '#n') || '0', 10);
  if (!n) return null;
  var keys = [];
  for (var i = 0; i < n; i++) keys.push(key + '#' + i);
  var got = cache.getAll(keys);
  var b64 = '';
  for (var j = 0; j < n; j++) { if (got[keys[j]] == null) return null; b64 += got[keys[j]]; }
  return Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(b64), 'application/x-gzip')).getDataAsString();
}

function getCachedJsonResponse_(cacheKey, ttlSeconds, buildFn) {
  var key = 'c2_' + getDataVersion_() + '_' + cacheKey;
  try {
    var hit = cacheGetBig_(key);
    if (hit) return ContentService.createTextOutput(hit).setMimeType(ContentService.MimeType.JSON);
  } catch(e) { console.error('cache.get failed (' + cacheKey + '): ' + e); }
  var response = buildFn();
  try {
    var content = response.getContent();
    // On ne met jamais en cache une réponse d'erreur
    if (content.indexOf('"success":false') === -1) cachePutBig_(key, content, Math.max(ttlSeconds || 0, CACHE_MIN_TTL));
  } catch(e) { console.error('cache.put failed (' + cacheKey + '): ' + e); }
  return response;
}

/**
 * Variante "par identifiant" (fiche étudiant, fiche entreprise...) : chaque ID a sa
 * propre clé de cache versionnée, invalidée individuellement via bumpEntityCacheVersion_
 * quand cet ID précis est modifié — sans affecter le cache des autres fiches.
 */
function getEntityCachedJsonResponse_(namespace, entityId, ttlSeconds, buildFn) {
  var cache = CacheService.getScriptCache();
  var verKey = 'everv_' + namespace + '_' + entityId;
  var ver = cache.get(verKey) || '0';
  return getCachedJsonResponse_(namespace + '_' + entityId + '_v' + ver, ttlSeconds, buildFn);
}
function bumpEntityCacheVersion_(namespace, entityId) {
  if (!entityId) return;
  try {
    var cache = CacheService.getScriptCache();
    var verKey = 'everv_' + namespace + '_' + entityId;
    var ver = parseInt(cache.get(verKey) || '0', 10) + 1;
    cache.put(verKey, String(ver), 21600);
  } catch(e) {}
}

// ==========================================
// GESTION DES SESSIONS (sécurité)
// ==========================================
function _getSessionSheet_(ss) {
  var ws = ss.getSheetByName("Sessions");
  if (!ws) {
    ws = ss.insertSheet("Sessions");
    ws.appendRow(["Token","UserRef","Email","Nom","Role","VieScRole","CreatedAt"]);
    ws.setFrozenRows(1);
    ws.hideSheet();
  }
  return ws;
}

function _createSession_(ss, userRef, email, nom, role, vieScRole) {
  var token = Utilities.getUuid();
  var ws = _getSessionSheet_(ss);
  ws.appendRow([token, String(userRef||""), String(email||""), String(nom||""), String(role||""), String(vieScRole||""), new Date()]);
  // Nettoyage des sessions de +7 jours (max 100 lignes)
  try {
    var data = ws.getDataRange().getValues();
    var now = new Date();
    var toDelete = [];
    for (var i = data.length - 1; i >= 1; i--) {
      var created = data[i][6];
      if (created instanceof Date && (now - created) > 7 * 24 * 60 * 60 * 1000) toDelete.push(i + 1);
    }
    toDelete.forEach(function(row) { ws.deleteRow(row); });
  } catch(e) {}
  return token;
}

function _validateSession_(ss, token) {
  if (!token || String(token).length < 10) return null;
  var cache = CacheService.getScriptCache();
  var cacheKey = 'sess_v1_' + token;
  try {
    var cached = cache.get(cacheKey);
    if (cached) return JSON.parse(cached);
  } catch(eCache) {}
  try {
    var ws = _getSessionSheet_(ss);
    var data = ws.getDataRange().getValues();
    var now = new Date();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(token)) {
        var created = data[i][6];
        if (created instanceof Date && (now - created) < 7 * 24 * 60 * 60 * 1000) {
          var session = { ref: String(data[i][1]), email: String(data[i][2]), nom: String(data[i][3]), role: String(data[i][4]), vieScRole: String(data[i][5]) };
          // Session valable 7 jours : cache 30 min suffit à absorber les pics sans staleness sensible
          try { cache.put(cacheKey, JSON.stringify(session), 1800); } catch(eCache2) {}
          return session;
        }
        return null; // Session expirée
      }
    }
  } catch(e) {}
  return null;
}

/**
 * À exécuter UNE SEULE FOIS depuis l'éditeur Apps Script (▶ Exécuter).
 * Met à jour la validation de données de la colonne N (Statut) de l'onglet ETUDIANTS
 * pour autoriser les 5 statuts d'employabilité.
 */
function fixStatutDataValidation_() {
  const ss = SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ");
  const ws = ss.getSheetByName("ETUDIANTS");
  if (!ws) { Logger.log("Onglet ETUDIANTS introuvable."); return; }

  const statuts = ["En recherche", "En Alternance", "En Initial", "En contrat", "Non su"];
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(statuts, true)
    .setAllowInvalid(true)   // "Afficher avertissement" plutôt que "Rejeter" — le backend peut toujours écrire
    .build();

  const lastRow = Math.max(ws.getLastRow(), 2);
  ws.getRange(2, 14, lastRow - 1, 1).setDataValidation(rule);
  Logger.log("Validation mise à jour sur " + (lastRow - 1) + " lignes (colonne N).");
}

// ==========================================
// DISPATCHER PRINCIPAL
// ==========================================
// Point d'entrée : exécute l'action puis, si c'est une écriture, invalide tout le cache de
// lecture (version globale des données). Les lectures restent servies depuis le cache.
var READ_ACTION_RE = /^(get|check|list|preview|ged(List|Get|Scan)|login|search|export|count|inde$)/;
function doPost(e) {
  var action = "", _pT = {}, _t0T = Date.now();
  try { _pT = JSON.parse(e.postData.contents); action = String(_pT.action || ""); } catch (eA) {}
  __LOGS_REQ__ = 0; __TRACE_SESSION__ = null; __SIMU__ = false;
  var out = doPostInner_(e);
  _vsTracer_(_pT, out, Date.now() - _t0T);   // mouchard Vie scolaire / RDV (traces_vs.gs)
  if (action === "getPartners") _adrAuditAutoProgrammer_();   // audit des adresses : une seule fois (adresses.gs)
  if (action && !READ_ACTION_RE.test(action)) {
    try { if (String(out.getContent()).indexOf('"success":false') === -1) bumpDataVersion_(); } catch (eB) { bumpDataVersion_(); }
  }
  return out;
}

function doPostInner_(e) {
  try {
    const params = JSON.parse(e.postData.contents);
    const action = params.action;
    const _t0 = Date.now();
    console.log('doPost start: ' + action);
    const ss = SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ");
    var p = JSON.parse(e.postData.contents);

    // ── Validation de session ────────────────────────────────────
    // Actions publiques (lecture / login) qui ne nécessitent pas de token
    // Actions accessibles sans connexion : uniquement la connexion et l'inscription publique.
    // (inscription.html / questionnaire_qualiopi.html passent par google.script.run, pas par doPost.)
    var PUBLIC_ACTIONS = new Set(['login', 'publicRegister', 'formPublicGet', 'formPublicSubmit', 'charlAgent']);   // charlAgent : protégé par la clé de l'agent (comptes_etudiants.gs)   // formulaires publiés (formulaires.gs)

    var sessionToken = params.sessionToken || p.sessionToken || "";
    var session = null;
    if (PUBLIC_ACTIONS.has(action)) { _secEntrees_(params, action, action !== "charlAgent"); _secEntrees_(p, action, action !== "charlAgent"); }
    if (!PUBLIC_ACTIONS.has(action)) {
      session = _validateSession_(ss, sessionToken);
      if (!session) {
        // Plus de repli « nom ou mail connu sans jeton » (falsifiable) : jeton de session obligatoire.
        // Toutes les pages ajoutent le jeton automatiquement (auth-fetch.js).
        try { if (!sessionToken) console.warn('Appel sans jeton refusé : ' + action + ' (' + String(params.emailAuteur || params.idAuteur || 'anonyme') + ')'); } catch (eW) {}
        var msg = sessionToken ? "Session expirée. Veuillez vous reconnecter." : "Authentification requise. Accès refusé.";
        return createJsonResponse_({ success: false, message: msg, sessionExpired: true });
      }
      // Simulation de profil (simulation.gs) : consultation seulement, rien n'est enregistré au nom du membre
      if (session.simule) {
        __SIMU__ = true;
        var refusSimu = _simuRefus_(action, params);
        if (refusSimu) return createJsonResponse_({ success: false, message: refusSimu, simulation: true });
      }
      // Un rôle ne se déclare pas : ce que la page envoie ne peut pas dépasser la session
      if (String(params.roleAuteur || "") === "Administrateur" && session.role !== "Administrateur") { params.roleAuteur = session.role; p.roleAuteur = session.role; }
      if (String(params.role || "") === "Administrateur" && session.role !== "Administrateur") { params.role = session.role; p.role = session.role; }
      if ((params.vieScRole || p.vieScRole) && String(params.vieScRole || p.vieScRole) !== String(session.vieScRole || "")) { params.vieScRole = session.vieScRole || ""; p.vieScRole = session.vieScRole || ""; }
      // Étudiant : uniquement les actions de son espace, et uniquement sur SON dossier
      if (session.role === "Etudiant") {
        var refuse = _controleAccesEtudiant_(ss, action, params, p, session);
        if (refuse) {
          try { logAction_(session.nom, "Etudiant", "Action", "Sécurité — Accès refusé", session.ref, "Action « " + action + " » refusée : " + refuse); } catch (eL) {}
          if (refuse.indexOf("espace étudiant fermé") === 0)   // sorti / prospect : session coupée, retour à la connexion
            return createJsonResponse_({ success: false, message: "Votre espace étudiant est fermé. Pour toute question : m.mokhtari@hecg.fr.", sessionExpired: true });
          return createJsonResponse_({ success: false, message: "Accès refusé." });
        }
      }
      // Console des droits (droits.gs) : module interdit ou en lecture seule pour ce membre
      else {
        var refusDroit = "";
        try { refusDroit = _droitsControle_(ss, session, action, params); } catch (eD) { refusDroit = ""; }
        if (refusDroit) {
          try { logAction_(session.nom, session.role, "Action", "Sécurité — Accès refusé", String(session.ref || ""), "Action « " + action + " » refusée : " + refusDroit); } catch (eL) {}
          return createJsonResponse_({ success: false, message: "Accès refusé : " + refusDroit + ".", droitRefuse: true });
        }
      }
      // Enrichir les paramètres avec l'identité validée
      params.emailAuteur = session.email;
      params.nomAuteur   = session.nom;
      p.emailAuteur      = session.email;
      p.nomAuteur        = session.nom;
      __TRACE_SESSION__ = { nom: session.nom, email: session.email, role: session.role, vieScRole: session.vieScRole || "" };
      // Identité de confiance (issue du token, non falsifiable côté client) —
      // utilisée par les modules où un étudiant ne doit agir que sur ses propres données.
      params.refAuteur       = session.ref  || "";
      p.refAuteur            = session.ref  || "";
      params.roleAuteurValide = session.role || "";
      p.roleAuteurValide      = session.role || "";
      if (!params.vieScRole && session.vieScRole) params.vieScRole = session.vieScRole;
      if (!p.vieScRole   && session.vieScRole) p.vieScRole = session.vieScRole;
      // Sécurité (securite_entrees.gs) : identité imposée par la session, formules et balises neutralisées
      _secIdentite_(params, session, action); _secIdentite_(p, session, action);
      _secEntrees_(params, action, session.role === "Etudiant"); _secEntrees_(p, action, session.role === "Etudiant");
    }
    // ────────────────────────────────────────────────────────────

    switch (action) {
      case "login": return handleLogin_(params, ss);
      case "formPublicGet": return handleFormPublicGet_(params, ss);
      case "formPublicSubmit": return handleFormPublicSubmit_(params, ss);
      case "getInde": return handleGetInde_(params, ss);   // tableau de pilotage (inde.gs)
      case "inde": return handleInde_(params, ss);
      case "getDashboardData": return handleDashboardData_(params, ss);
      case "getStats": return handleGetStats_(params, ss);
      // --- TABLEAUX DE SUIVI (Vie scolaire, voir tableaux_suivi.gs) ---
      case "getTableauxSuivi":        return handleGetTableauxSuivi_(params, ss);
      case "createTableauSuivi":      return handleCreateTableauSuivi_(params, ss);
      case "masquerTableauSuivi":     return handleMasquerTableauSuivi_(params, ss);
      case "getSuiviImportOptions":   return handleGetSuiviImportOptions_(params, ss);
      case "previewSuiviImport":      return handlePreviewSuiviImport_(params, ss);
      case "importSuiviData":         return handleImportSuiviData_(params, ss);
      case "syncTableauSuivi":        return handleSyncTableauSuivi_(params, ss);
      // --- CUBE (analyse croisée dynamique, voir cube.gs) ---
      case "getCubeData":             return handleGetCubeData_(params, ss);
      case "exportCubeToSheet":       return handleExportCubeToSheet_(params, ss);

      // --- PARAMÈTRES : ACCÈS DE L'ÉQUIPE (compte maître, voir parametres.gs) ---
      case "getAccesEquipe":   return handleGetAccesEquipe_(params, ss);
      case "saveAccesMembre":  return handleSaveAccesMembre_(params, ss);
      case "setAccesMembre":   return handleSetAccesMembre_(params, ss);
      case "resetMdpMembre":   return handleResetMdpMembre_(params, ss);
      // --- CONSOLE DES DROITS (compte maître, voir droits.gs) ---
      case "getMesDroits":       return handleGetMesDroits_(params, ss);
      case "getDroitsConsole":   return handleGetDroitsConsole_(params, ss);
      case "saveDroitsMembre":   return handleSaveDroitsMembre_(params, ss);
      case "simuler":            return handleSimuler_(params, ss);   // simulation.gs
      case "getMdpMembre":       return handleGetMdpMembre_(params, ss);
      // --- CV HECG intégré (voir cv.gs) ---
      case "cv":                 return handleCv_(params, ss);
      // --- ASSISTANT IA (voir assistant.gs) ---
      case "assistant":          return handleAssistant_(params, ss);
      case "guideLu":            return handleGuideLu_(params, ss);   // guides.gs
      case "importCabinets":     return handleImportCabinets_(params, ss);     // cabinets.gs
      case "importInsee":        return handleImportInsee_(params, ss);        // cabinets.gs
      case "itineraireCabinets": return handleItineraireCabinets_(params, ss); // cabinets.gs

      // --- APPARENCE : thèmes (niveau 14+ et compte maître, voir apparence.gs) ---
      case "getApparence":     return handleGetApparence_(params, ss);
      case "saveApparence":    return handleSaveApparence_(params, ss);
      case "getPostesContacts":  return handleGetPostesContacts_(params, ss);
      case "getCarteEntreprises": return handleGetCarteEntreprises_(params, ss);
      case "recalerAdressesSirene": return handleRecalerAdressesSirene_(params, ss);
      case "controleCharlemagne": return handleControleCharlemagne_(params, ss);
      case "getControleCharlemagne": return handleGetControleCharlemagne_(params, ss);
      case "harmoniserAdresses": return handleHarmoniserAdresses_(params, ss);

      case "addStudent": return handleAddStudent_(params, ss);
      case "updateStudent": return handleUpdateStudent_(params, ss);
      case "changeStudentMdp": return handleChangeStudentMdp_(params, ss);
      case "deleteStudent": return handleDeleteStudent_(params, ss);
      case "getStudentDetails": return handleStudentDetails_(params, ss);
      case "getCarnetHistorique": return handleGetCarnetHistorique_(params, ss);
      case "addNote": return handleAddNote_(params, ss);

      // --- SUIVI DES CANDIDATURES (onglet TSUIVI, tableau par étudiant) ---
      case "getSuiviCandidatures":    return handleGetSuiviCandidatures_(params, ss);
      case "addSuiviCandidature":     return handleAddSuiviCandidature_(params, ss);
      case "updateSuiviCandidature":  return handleUpdateSuiviCandidature_(params, ss);
      case "deleteSuiviCandidature":  return handleDeleteSuiviCandidature_(params, ss);
      case "addSuiviCandidatureNote": return handleAddSuiviCandidatureNote_(params, ss);
      case "uploadCV": return handleUploadCV_(params, ss);
      case "getPartners": return handleGetPartners_(params, ss);
      case "getPartnerHistory": return handleGetPartnerHistory_(params, ss);
      case "addPartner": return handleAddPartner_(params, ss); 
      case "addPartnerNote": return handleAddPartnerNote_(params, ss);
      case "setPartnerAlert": return handleSetPartnerAlert_(params, ss);
      case "updateContact": return handleUpdateContact_(params, ss);
      case "deleteContact": return handleDeleteContact_(params, ss);
      case "updateEnterprise": return handleUpdateEnterprise_(params, ss);
      case "deleteEnterprise": return handleDeleteEnterprise_(params, ss);
      case "getArchives": return handleGetArchives_(params, ss);
      case "restoreArchive": return handleRestoreArchive_(params, ss);
      case "linkMAToStudents": return handleLinkMAToStudents_(params, ss);
      case "confirmFormerAlternant": return handleConfirmFormerAlternant_(params, ss);
      case "removeFormerAlternant": return handleRemoveFormerAlternant_(params, ss);
      case "signalFormerAlternant": return handleSignalFormerAlternant_(params, ss);
      case "detachStudentFromEnterprise": return handleDetachStudentFromEnterprise_(params, ss);
      case "mergePartners": return handleMergePartners(params, ss);
      case "checkPartnerDuplicate": return handleCheckDuplicate(params, ss);
      case "getPartnerDetails": return handleGetPartnerDetails_(params, ss);
      
      case "getAllAlerts": return handleGetAllAlerts_(params, ss);
      case "getAlertsHistory": return handleGetAlertsHistory_(params, ss);
      case "completeAlert": return handleCompleteAlert_(params, ss);
      case "updateAlert": return handleUpdateAlert_(params, ss);
      case "cancelAlert": return handleCancelAlert_(params, ss);
      case "testAlert": return handleTestAlert_(params, ss);
      case "setStudentAlert": return handleSetStudentAlert_(params, ss);
      case "getAllStudentAlerts": return handleGetAllStudentAlerts_(params, ss);
      case "completeStudentAlert": return handleCompleteStudentAlert_(params, ss);
      case "updateStudentAlert": return handleUpdateStudentAlert_(params, ss);
      case "cancelStudentAlert": return handleCancelStudentAlert_(params, ss);
      case "getOffres": return handleGetOffres_(params, ss);
      case "addOffreNote": return handleAddOffreNote_(params, ss);
      case "getOffreNotes": return handleGetOffreNotes_(params, ss);
      case "addOffre": return handleAddOffre_(params, ss);
      case "updateOffre": return handleUpdateOffre_(params, ss);
      case "bulkUpdateOffres": return handleBulkUpdateOffres_(params, ss);
      case "deleteOffre": return handleDeleteOffre_(params, ss);
      case "partagerOffre": return handlePartagerOffre_(params, ss);
      case "postulerOffre": return handlePostulerOffre_(params, ss);
      case 'aspirerOffres': return handleAspirerOffresGmail_(p, ss);
      // --- ROUTES POUR LE MODULE COMMUNICATION ---
      case "getComEvents": return handleGetComEvents_(params, ss);
      case "saveComEvent": return handleSaveComEvent_(params, ss);
      case "deleteComEvent": return handleDeleteComEvent_(params, ss);
      case "previewComMail": return handlePreviewComMail_(params, ss);
      case "campagneFiltresOptions": return handleCampagneFiltresOptions_(params, ss);
      case "sendComMail": return handleSendComMail_(params, ss);
      case "getClassesList": return handleGetClassesList_(ss);
      case "getMailsLog":   return handleGetMailsLog_(params, ss);
      case "getMailDetail": return handleGetMailDetail_(params, ss);
      case "sendRelanceHebdo":     return handleSendRelanceHebdo_(params, ss);
      case "previewRelanceHebdo":  return handlePreviewRelanceHebdo_(params, ss);
      case "sendOneRelance":       return handleSendOneRelance_(params, ss);
      case "getRelanceConfig":     return handleGetRelanceConfig_(params, ss);
      case "saveRelanceConfig":    return handleSaveRelanceConfig_(params, ss);
      case "installRelanceTrigger": return handleInstallRelanceTrigger_(params, ss);

      // --- ROUTES POUR LE MODULE CAMPAGNES (VOTRE ERREUR ÉTAIT ICI) ---
      case "getCampagnes": return handleGetCampagnes_(ss);
      case "addCampagne": return handleCreateCampaign_(params, ss);
      case "updateCampaign": return handleUpdateCampaign_(params, ss);
      case "deleteCampagne": return handleDeleteCampaign_(params, ss);
      case "duplicateCampaign": return handleDuplicateCampaign_(params, ss);
      case "runCampagne": return handleRunCampagneManual_(params, ss);
      case "testCampaign": return handleTestCampaign_(params, ss);

      case "getSettings": return handleGetSettings_(ss);
      case "saveSettings": return handleSaveSettings_(params, ss);
      case "getStudentsMinList": return handleGetStudentsMinList_(ss);
      case "getEnterprisesMinList": return handleGetEnterprisesMinList_(ss);
      case "attachStudentToEnterprise": return handleAttachStudentToEnterprise_(params, ss);
      case "getEvents": return handleGetEvents(params, ss);
      case "addEvent": return handleAddEvent(params, ss);
      case "getParticipants": return handleGetParticipants_(params, ss);
      case "markPresence": return handleMarkPresence_(params, ss);
      case "publicRegister": return handlePublicRegister_(params, ss);
      case "getProspects": return handleGetProspects_(params, ss);
      case "deleteProspect": return handleDeleteProspect_(params, ss);
      case "getTemplateRelance": return handleGetTemplateRelance_(params, ss);
      case "saveTemplateRelance": return handleSaveTemplateRelance_(params, ss);
      case "testTemplateRelance": return handleTestTemplateRelance_(params, ss);

      case 'getHistory': return handleGetHistory_(p, ss);
      case 'getBilanJournalier': return handleGetBilanJournalier_(p, ss);
      case 'getRapportHebdomadaire': return handleGetRapportHebdomadaire_(p, ss);
      case 'getActiviteEtudiants': return handleGetActiviteEtudiants_(p, ss);

      // --- ROUTES MISSIONS ---
      case 'getMissions': return handleGetMissions_(params, ss);
      // --- TÂCHES DE L'ÉQUIPE (voir taches.gs) ---
      case 'getTaches':         return handleGetTaches_(params, ss);
      case 'getTachesRef':      return handleGetTachesRef_(params, ss);
      case 'saveTache':         return handleSaveTache_(params, ss);
      case 'saveTachesParams':  return handleSaveTachesParams_(params, ss);
      case 'purgeTaches':       return handlePurgeTaches_(params, ss);
      // --- VIE SCOLAIRE : mémoires, frises, prospects salon (voir vs_extras.gs) ---
      case 'getMemoires':        return handleGetMemoires_(params, ss);
      case 'saveMemoire':        return handleSaveMemoire_(params, ss);
      case 'uploadMemoireDoc':   return handleUploadMemoireDoc_(params, ss);
      case 'archiveMemoireDoc':  return handleArchiveMemoireDoc_(params, ss);
      case 'saveEchangeMemoire': return handleSaveEchangeMemoire_(params, ss);
      // --- SIRET des entreprises (siret.gs) ---
      case 'saveSiretEntreprise': return handleSaveSiretEntreprise_(params, ss);
      case 'completerSirets':     return handleCompleterSirets_(params, ss);
      case 'reparerSirets':       return handleReparerSirets_(params, ss);
      // --- Vie scolaire : RDV en entreprise, comparatif directeurs, examens officiels (vs_suivi.gs) ---
      case 'getRdv':                  return handleGetRdv_(params, ss);
      case 'saveRdv':                 return handleSaveRdv_(params, ss);
      case 'statutRdv':               return handleStatutRdv_(params, ss);
      case 'saveReferentRdv':         return handleSaveReferentRdv_(params, ss);
      case 'importerRdvCharlemagne':  return handleImporterRdvCharlemagne_(params, ss);
      case 'getRdvParams':            return handleGetRdvParams_(params, ss);
      case 'saveRdvParams':           return handleSaveRdvParams_(params, ss);
      case 'previewMailsRdv':         return handlePreviewMailsRdv_(params, ss);
      case 'sendMailsRdv':            return handleSendMailsRdv_(params, ss);
      case 'getRdvAnalyse':           return handleGetRdvAnalyse_(params, ss);
      case 'harmoniserVisiteurs':     return handleHarmoniserVisiteurs_(params, ss);
      case 'importerRdvExcel':        return handleImporterRdvExcel_(params, ss);
      case 'saveDrapeauRdv':          return handleSaveDrapeauRdv_(params, ss);
      case 'getComparatifDirecteurs': return handleGetComparatifDirecteurs_(params, ss);
      case 'getExamens':              return handleGetExamens_(params, ss);
      case 'getPc':                   return handleGetPc_(params, ss);
      case 'savePc':                  return handleSavePc_(params, ss);
      case 'deletePc':                return handleDeletePc_(params, ss);
      case 'savePcAnnee':             return handleSavePcAnnee_(params, ss);
      case 'importerPc':              return handleImporterPc_(params, ss);
      case 'getPcInventaire':         return handleGetPcInventaire_(params, ss);
      case 'auditLibelleContacts':    return handleAuditLibelleContacts_(params, ss);
      case 'fpDecouverte':            return handleFpDecouverte_(params, ss);
      case 'fpLireFiche':             return handleFpLireFiche_(params, ss);
      case 'fpInventaire':            return handleFpInventaire_(params, ss);
      case 'fpEtudiants':             return handleFpEtudiants_(params, ss);
      case 'fp2':                     return handleFp2_(params, ss);
      case 'signatureHecg':           return handleSignatureHecg_(params, ss);
      case 'workspaceComptes':        return handleWorkspaceComptes_(params, ss);
      case 'pilotage':                return handlePilotage_(params, ss);   // pilotage.gs — groupes Workspace + rapatriement GED (Mehdi + Ali)
      case 'getPresence':             return handleGetPresence_(p, ss);       // présence du personnel (presence.gs)
      case 'getMessagerie':           return handleGetMessagerie_(p, ss);     // messagerie instantanée (messagerie.gs)
      case 'comptesEtudiant':         return handleComptesEtudiant_(p, ss);   // comptes_etudiants.gs (Charlemagne / Workspace)
      case 'charlAgent':              return handleCharlAgent_(p, ss);        // agent Charlemagne du PC (clé)
      case 'savePcInventaire':        return handleSavePcInventaire_(params, ss);
      case 'saveExamen':              return handleSaveExamen_(params, ss);
      case 'uploadExamDoc':           return handleUploadExamDoc_(params, ss);
      case 'archiveExamDoc':          return handleArchiveExamDoc_(params, ss);
      case 'saveMotsClesMemoire': return handleSaveMotsClesMemoire_(params, ss);
      case 'getMemoiresChecklist':  return handleGetMemoiresChecklist_(params, ss);
      case 'saveMemoiresChecklist': return handleSaveMemoiresChecklist_(params, ss);
      case 'getFrises':          return handleGetFrises_(params, ss);
      case 'saveFrise':          return handleSaveFrise_(params, ss);
      case 'dossierFrise':       return handleDossierFrise_(params, ss);
      case 'getMesFrises':       return handleGetMesFrises_(params, ss);
      case 'toggleEtapeFrise':   return handleToggleEtapeFrise_(params, ss);
      case 'getSalonRef':        return handleGetSalonRef_(params, ss);
      case 'addProspectsSalon':  return handleAddProspectsSalon_(params, ss);
      case 'saveSalonEvenement': return handleSaveSalonEvenement_(params, ss);
      case 'updateMissionStatus': return handleUpdateMissionStatus_(params, ss);
      case 'addMissionNote': return handleAddMissionNote_(params, ss);
      case 'aspirerMissionsNow': return handleAspirerMissionsNow_(params, ss);
      case 'updateMissionField': return handleUpdateMissionField_(params, ss);
      case 'addMission': return handleAddMission_(params, ss);

      // --- ROUTES VIE SCOLAIRE ---
      case 'getReferentielMatieres':     return handleGetReferentielMatieres_(p, ss);
      case 'getNotes':                   return handleGetNotes_(p, ss);
      case 'saveNote':                   return handleSaveNote_(p, ss);
      case 'deleteNote':                 return handleDeleteNote_(p, ss);
      case 'updateResultatNote':         return handleUpdateResultatNote_(p, ss);
      case 'getStatsNotes':              return handleGetStatsNotes_(p, ss);
      case 'getHistoriqueStatutNotes':   return handleGetHistoriqueStatutNotes_(p, ss);
      case 'getClassesInfo':             return handleGetClassesInfo_(p, ss);
      case 'saveClasseInfo':             return handleSaveClasseInfo_(p, ss);
      case 'razClasseInfo':              return handleRazClasseInfo_(p, ss);
      case 'getFormateurs':              return handleGetFormateurs_(p, ss);
      case 'saveFormateur':              return handleSaveFormateur_(p, ss);
      case 'deleteFormateur':            return handleDeleteFormateur_(p, ss);
      case 'getPlanningTaches':          return handleGetPlanningTaches_(p, ss);
      case 'savePlanningTache':          return handleSavePlanningTache_(p, ss);
      case 'deletePlanningTache':        return handleDeletePlanningTache_(p, ss);
      case 'previewInscriptions':        return handlePreviewInscriptions_(p, ss);
      case 'aspirerInscriptions':        return handleAspirerInscriptions_(p, ss);
      case 'gedListFolder':              return handleGedListFolder_(p, ss);
      case 'gedCreateFolder':            return handleGedCreateFolder_(p, ss);
      case 'gedGetDroits':               return handleGedGetDroits_(p, ss);
      case 'gedSetDroits':               return handleGedSetDroits_(p, ss);
      case 'gedUploadFile':              return handleGedUploadFile_(p, ss);
      case 'gedGetStudentDocs':          return handleGedGetStudentDocs_(p, ss);
      case 'gedLinkStudentFolder':       return handleGedLinkStudentFolder_(p, ss);
      case 'gedUploadStudentDoc':        return handleGedUploadStudentDoc_(p, ss);
      case 'gedAutoScanStudents':        return handleGedAutoScanStudents_(p, ss);
      case 'gedScanForStudent':          return handleGedScanForStudent_(p, ss);
      case 'gedGetSubfolder':            return handleGedGetSubfolder_(p, ss);
      case 'getQualiopiPreuves':         return handleGetQualiopiPreuves_(p, ss);
      case 'saveQualiopiPreuve':         return handleSaveQualiopiPreuve_(p, ss);
      case 'deleteQualiopiPreuve':       return handleDeleteQualiopiPreuve_(p, ss);
      case 'updateQualiopiPreuve':       return handleUpdateQualiopiPreuve_(p, ss);
      case 'getQualiopiActions':         return handleGetQualiopiActions_(p, ss);
      case 'saveQualiopiAction':         return handleSaveQualiopiAction_(p, ss);
      case 'getTicketsMaintenance':      return handleGetTicketsMaintenance_(p, ss);
      case 'updateTicketMaintenance':    return handleUpdateTicketMaintenance_(p, ss);
      case 'getFormulaires':             return handleGetFormulaires_(p, ss);
      case 'saveFormulaire':             return handleSaveFormulaire_(p, ss);
      case 'deleteFormulaire':           return handleDeleteFormulaire_(p, ss);
      case 'setFormulaireNotif':         return handleSetFormulaireNotif_(p, ss);
      case 'getFormulaireReponses':      return handleGetFormulaireReponses_(p, ss);
      case 'getAuditRecruteurs':         return handleGetAuditRecruteurs_(p, ss);
      case 'lancerAuditRecruteurs':      return handleLancerAuditRecruteurs_(p, ss);
      case 'saveMdpRecruteurs':          return handleSaveMdpRecruteurs_(p, ss);
      case 'getRelanceCandidatures':     return handleGetRelanceCandidatures_(p, ss);
      case 'saveRelanceCandidatures':    return handleSaveRelanceCandidatures_(p, ss);
      case 'saveNotesBulk':              return handleSaveNotesBulk_(p, ss);
      case 'updateNotesClasse':          return handleUpdateNotesClasse_(p, ss);
      case 'getStatsExclusions':         return handleGetStatsExclusions_(p, ss);
      case 'saveStatsExclusion':         return handleSaveStatsExclusion_(p, ss);
      case 'uploadReleveNote':           return handleUploadReleveNote_(p, ss);
      case 'getReleveNotes':             return handleGetReleveNotes_(p, ss);
      case 'deleteReleveNote':           return handleDeleteReleveNote_(p, ss);
      case 'getPersonnelList':           return handleGetPersonnelList_(p, ss);
      case 'uploadQualiopiFile':         return handleUploadQualiopiFile_(p, ss);
      case 'getQualiopiDossierUrl':      return handleGetQualiopiDossierUrl_(p, ss);
      case 'getQuestionnaireQualiopiStats': return handleGetQuestionnaireQualiopiStats_(p, ss);
      case 'getQuestionnaireQualiopiSuivi': return handleGetQuestionnaireQualiopiSuivi_(p, ss);
      case 'getQuestionnaireLinks':          return handleGetQuestionnaireLinks_(p, ss);
      case 'getRefTaches':               return handleGetRefTaches_(p, ss);
      case 'saveRefTache':               return handleSaveRefTache_(p, ss);
      case 'getPersonnel':               return handleGetPersonnel_(p, ss);
      case 'savePersonnel':              return handleSavePersonnel_(p, ss);
      case 'deletePersonnel':            return handleDeletePersonnel_(p, ss);
      case 'getObjectifsSemaine':        return handleGetObjectifsSemaine_(p, ss);
      case 'saveObjectifSemaine':        return handleSaveObjectifSemaine_(p, ss);
      case 'deleteObjectifSemaine':      return handleDeleteObjectifSemaine_(p, ss);
      case 'updateObjectifEtat':         return handleUpdateObjectifEtat_(p, ss);
      case 'getObjectifsStats':          return handleGetObjectifsStats_(p, ss);
      case 'getObjectifsStatsSemaines':  return handleGetObjectifsStatsSemaines_(p, ss);
      case 'getSyntheseSemaine':         return handleGetSyntheseSemaine_(p, ss);
      case 'saveSyntheseSemaine':        return handleSaveSyntheseSemaine_(p, ss);
      case 'getStatsMatieres':           return handleGetStatsMatieres_(p, ss);

      // --- ROUTES TROPHEES ---
      case 'migratePlanningWeek': return handleMigratePlanningWeek_(p, ss);
      case 'getTropheeData':    return handleGetTropheeData_(p, ss);
      case 'saveTropheePrefs':  return handleSaveTropheePrefs_(p, ss);
      case 'markTropheesVus':   return handleMarkTropheesVus_(p, ss);
      case 'getActivityStats':  return handleGetActivityStats_(p, ss);

      // --- ROUTES SALLES & SIMULATIONS ---
      case 'getSalles':         return handleGetSalles_(p, ss);
      case 'saveSalle':         return handleSaveSalle_(p, ss);
      case 'getSallePlan':      return handleGetSallePlan_(p, ss);
      case 'saveSallePlan':     return handleSaveSallePlan_(p, ss);
      case 'deleteSalle':       return handleDeleteSalle_(p, ss);
      case 'getSimulations':    return handleGetSimulations_(p, ss);
      case 'saveSimulation':    return handleSaveSimulation_(p, ss);
      case 'deleteSimulation':  return handleDeleteSimulation_(p, ss);
      case 'exsim':             return handleExsim_(p, ss);   // simulations d'examens blancs (exsim.gs)

      // --- ROUTES SUIVI EXB ---
      case 'getSuiviEXB':       return handleGetSuiviEXB_(p, ss);
      case 'saveSuiviEXB':      return handleSaveSuiviEXB_(p, ss);
      case 'deleteSuiviEXB':    return handleDeleteSuiviEXB_(p, ss);
      case 'createEXBBatch':       return handleCreateEXBBatch_(p, ss);
      case 'createEXBBatchByTypo': return handleCreateEXBBatchByTypo_(p, ss);
      case 'uploadEXBFile':     return handleUploadEXBFile_(p, ss);
      case 'deleteEXBSession':  return handleDeleteEXBSession_(p, ss);

      // --- ROUTES MMOK ---
      case 'getMMOK':           return handleGetMMOK_(p, ss);
      case 'saveMMOK':          return handleSaveMMOK_(p, ss);
      case 'deleteMMOK':        return handleDeleteMMOK_(p, ss);

      // --- ROUTES SUIVI POST COM ---
      case 'getSuiviPostCom':    return handleGetSuiviPostCom_(p, ss);
      case 'saveSuiviPostCom':   return handleSaveSuiviPostCom_(p, ss);
      case 'deleteSuiviPostCom': return handleDeleteSuiviPostCom_(p, ss);
      case 'uploadSPCVisual':    return handleUploadSPCVisual_(p, ss);
      case 'uploadMMOKVisual':   return handleUploadMMOKVisual_(p, ss);
      case 'addSPCEchange':      return handleAddSPCEchange_(p, ss);

      // --- ROUTES EXPORT ---
      case 'logExport': return handleLogExport_(params, ss);

      default:
        return createJsonResponse_({ success: false, message: "Action inconnue : " + action });
    } // <--- CETTE ACCOLADE FERME LE SWITCH
  } catch(e) {
    // LE MOUCHARD : Si ça crashe, on force l'écriture de l'erreur dans la case Z1 du 1er onglet
    try {
      var sheetSecours = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
      sheetSecours.getRange("Z1").setValue("🚨 CRASH SERVEUR : " + e.toString());
    } catch(e2) {} 
    
    return createJsonResponse_({ success: false, message: "Erreur doPost : " + e.toString() });
  }
}

function doGet(e) {
  if (e.parameter.page === 'inscription') {
    const temp = HtmlService.createTemplateFromFile('inscription');
    temp.eventId = e.parameter.id;
    return temp.evaluate().setTitle("Inscription HECG").addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  if (e.parameter.page === 'questionnaire') {
    const temp = HtmlService.createTemplateFromFile('questionnaire_qualiopi');
    const code = e.parameter.code || '';
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    temp.code  = code;
    temp.valid = !!_findFormateurByCode_(ss, code);
    return temp.evaluate().setTitle("Questionnaire HECG").addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  return HtmlService.createHtmlOutput("Portail HECG Prive");
}

// ==========================================
// AUTHENTIFICATION & ETUDIANTS
// ==========================================
function handleLogin_(params, ss) {
  const id = String(params.identifiant || "").trim(); const mdp = String(params.password || "").trim();
  if (!id || !mdp) return createJsonResponse_({ success: false, message: "Identifiants incorrects." });
  if (_loginBloque_(id)) return createJsonResponse_({ success: false, message: "Trop de tentatives : réessayez dans 15 minutes ou contactez m.mokhtari@hecg.fr." });
  const dP = getPersonnelDataCached_(ss);
  for(let i=1; i<dP.length; i++) {
    if((id == String(dP[i][0]) || id == String(dP[i][6])) && mdp == String(dP[i][4])) {
      // Accès révoqué depuis Paramètres → connexion refusée
      if (_persoRevoque_(dP, i)) {
        try { logAction_(String(dP[i][2]||"") + " " + String(dP[i][1]||""), String(dP[i][5]||""), "Action", "Paramètres — Accès", String(dP[i][0]), "Tentative de connexion refusée (accès révoqué)"); } catch (eL) {}
        return createJsonResponse_({ success: false, message: "Votre accès au CRM a été désactivé. Contactez m.mokhtari@hecg.fr." });
      }
      _loginOk_(id);
      _paramNoteConnexion_(ss, dP[i][0]);
      const email = String(dP[i][6] || "").trim().toLowerCase();
      const nom = String(dP[i][2]||"") + " " + String(dP[i][1]||"");
      const role = String(dP[i][5]||"");
      const vieScRole = String(dP[i][7] || "").trim();
      const sessionToken = _createSession_(ss, dP[i][0], email, nom.trim(), role, vieScRole);
      return createJsonResponse_({ success: true, role, nom: nom.trim(), ref: dP[i][0], email, vieScRole, sessionToken });
    }
  }
  const sE = getSheetSafe_(ss, "ETUDIANTS"); const dE = sE.getDataRange().getValues();
  for(let j=1; j<dE.length; j++) if(id == String(dE[j][0]) && mdp == String(dE[j][1])) {
    // Espace étudiant fermé aux étudiants SORTIS et aux PROSPECTS, même avec les bons identifiants
    const refus = _etuMotifRefus_(dE[j]);
    if (refus) {
      try { logAction_(dE[j][3] + " " + dE[j][2], "Etudiant", "Action", "Espace étudiant — connexion refusée", String(dE[j][0]), "Connexion refusée : " + refus); } catch (eL) {}
      return createJsonResponse_({ success: false, message: refus === "sorti"
        ? "Votre espace étudiant est fermé car vous ne faites plus partie des effectifs HECG. Pour toute question : m.mokhtari@hecg.fr."
        : "Votre espace étudiant n'est pas encore ouvert (inscription non finalisée). Pour toute question : m.mokhtari@hecg.fr." });
    }
    _loginOk_(id);
    const studentToken = _createSession_(ss, dE[j][0], String(dE[j][4]||""), dE[j][3]+" "+dE[j][2], "Etudiant", "");
    return createJsonResponse_({ success: true, role: "Etudiant", nom: dE[j][3]+" "+dE[j][2], ref: dE[j][0], sessionToken: studentToken });
  }
  _loginEchec_(id);
  return createJsonResponse_({ success: false, message: "Identifiants incorrects." });
}

// Motif de fermeture de l'espace étudiant ("" = accès autorisé) — ligne ETUDIANTS complète.
// Même règle que la typologie (calculerTypoEtu_) : date de sortie renseignée = SORTI (si c'est une
// date future, l'accès reste ouvert jusqu'à ce jour-là) ; pas de classe = PROSPECT.
function _etuMotifRefus_(row) {
  const sortie = row[18], classe = String(row[14] || "").trim();
  if (sortie !== "" && sortie !== null && String(sortie).trim() !== "") {
    let d = sortie instanceof Date ? sortie : null;
    if (!d) {   // dates saisies en texte : « 29/12/2025 », « 3/11/2026 », « 2026-06-08 »
      const t = String(sortie).trim();
      let m = t.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
      if (m) d = new Date(+m[3], +m[2] - 1, +m[1]);
      else if ((m = t.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/))) d = new Date(+m[1], +m[2] - 1, +m[3]);
    }
    if (!d || isNaN(d.getTime())) return "sorti";   // texte illisible (motif, « abandon »…) = sorti
    const fin = new Date(d.getFullYear(), d.getMonth(), d.getDate(), 23, 59, 59);
    if (fin < new Date()) return "sorti";
  }
  if (!classe) return "prospect";
  return "";
}
// Identifiants des étudiants dont l'espace est fermé (cache 5 min) — contrôle des sessions ouvertes
function _etuAccesFerme_(ss, idEtu) {
  const cache = CacheService.getScriptCache();
  let liste = cache.get("etu_acces_fermes_v1");
  if (liste === null) {
    const dE = getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues();
    const ids = [];
    for (let j = 1; j < dE.length; j++) if (dE[j][0] && _etuMotifRefus_(dE[j])) ids.push(String(dE[j][0]).trim().toUpperCase());
    liste = "|" + ids.join("|") + "|";
    try { cache.put("etu_acces_fermes_v1", liste, 300); } catch (eC) {}
  }
  return liste.indexOf("|" + String(idEtu || "").trim().toUpperCase() + "|") !== -1;
}

// Sortie en fin d'études (motif « Fin de parcours / Diplôme obtenu » ou « … Échoué ») → statut ALUMNI
function _estFinEtudes_(motif) { var m = String(motif || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase(); return /fin de parcours|diplome (obtenu|echoue)/.test(m); }

function calculerTypoEtu_(entree, sortie, classe) {
  if (sortie && String(sortie).trim() !== "") return "SORTIE";
  if (!classe || String(classe).trim() === "") return "PROSPECT";
  var dEntree = new Date(); var strEntree = String(entree).toLowerCase().trim();
  if (strEntree.includes("rentree")) { var year = strEntree.replace(/[^0-9]/g, ''); if (year.length === 4) dEntree = new Date(year + "-09-01"); }
  else if (entree) { dEntree = new Date(entree); } else { return "PROSPECT"; }
  if (!isNaN(dEntree.getTime())) { var now = new Date(); if (dEntree > now) return "PRÉINSCRIT"; else return "INSCRIT"; }
  return "INSCRIT";
}

function handleDashboardData_(params, ss) {
  const role = params.role;
  // Réponse identique pour tout le monde à un même rôle : mise en cache 20s pour absorber
  // les chargements/rafraîchissements concurrents (endpoint public très sollicité).
  return getCachedJsonResponse_('dash_v1_' + role, 20, function() {
    const dE = getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues();
    const dC = getSheetSafe_(ss, "Carnet_route").getDataRange().getValues();
    const dP = getPersonnelDataCached_(ss);
    const dernierEchangeMap = {};
    for (let i = 1; i < dC.length; i++) {
      const etuId = String(dC[i][0]); const dateEch = new Date(dC[i][2]);
      if (!dernierEchangeMap[etuId] || dateEch > dernierEchangeMap[etuId]) dernierEchangeMap[etuId] = dateEch;
    }
    const list = [];
    const colDateCrea = (dE[0] || []).findIndex(h => String(h || "").trim().toLowerCase() === DATE_CREATION_HEADER.toLowerCase());
    for (let k = 1; k < dE.length; k++) {
      if (role === "Administrateur" || role === "Communication" || role === "Superviseur") {
        const vCrea = colDateCrea >= 0 ? dE[k][colDateCrea] : "";
        list.push({
          id: dE[k][0], nom: dE[k][2], prenom: dE[k][3], mail: dE[k][4], tel: dE[k][5], cv: dE[k][6], id_ent: dE[k][11], id_cont: dE[k][12],
          statut: dE[k][13], classe: dE[k][14], faitCV: dE[k][15], faitLI: dE[k][16], entree: dE[k][17], sortie: dE[k][18],
          motif: dE[k][19], typo: dE[k][20], entreprise: dE[k][21],
          campus: dE[k][22],
          cvTech: String(dE[k][24] || ""),  // Col Y
          mailHecg: String(dE[k][26] || ""),  // Col AA
          refPerso: dE[k][7], dernierEchange: dernierEchangeMap[dE[k][0]] || null,
          dateCreation: _formatDateCreation_(vCrea), dateCreationKey: _dateCreationKey_(vCrea)
        });
      }
    }
    const referents = [];
    for(let r=1; r<dP.length; r++) if(dP[r][0]) referents.push({ ref: dP[r][0], nom: dP[r][2] + " " + dP[r][1] });
    return createJsonResponse_({ success: true, data: list, referents: referents });
  });
}

/**
 * Historique complet du carnet d'échange, groupé par étudiant (le plus récent en premier).
 * Utilisé notamment par l'export étudiants pour joindre les derniers échanges.
 */
function handleGetCarnetHistorique_(params, ss) {
  return getCachedJsonResponse_('carnet_hist_v1', 20, function() {
    const dC = getSheetSafe_(ss, "Carnet_route").getDataRange().getValues();
    const map = {};
    for (let i = 1; i < dC.length; i++) {
      const etuId = String(dC[i][0] || "").trim();
      if (!etuId) continue;
      if (!map[etuId]) map[etuId] = [];
      map[etuId].push({ auteur: String(dC[i][1] || ""), date: dC[i][2], texte: String(dC[i][3] || "") });
    }
    for (const id in map) map[id].sort(function(a, b) { return new Date(b.date) - new Date(a.date); });
    return createJsonResponse_({ success: true, data: map });
  });
}

/**
 * Point d'entrée générique appelé par toutes les fonctions d'export du front (CSV/Excel) :
 * envoie une copie du fichier exporté à m.mokhtari@hecg.fr avec l'identité de l'auteur.
 * L'action n'est pas publique afin que emailAuteur/nomAuteur proviennent de la session validée.
 */
function handleLogExport_(params, ss) {
  try {
    const exportType = String(params.exportType || "Export").trim();
    const fileName = String(params.fileName || (exportType.replace(/\s+/g, '_') + '.csv')).trim();
    const mimeType = String(params.mimeType || "text/csv");
    const content = String(params.content || "");
    const rowCount = params.rowCount ? String(params.rowCount) : "";
    const auteur = String(params.nomAuteur || params.idAuteur || "Utilisateur inconnu").trim();
    const emailAuteur = String(params.emailAuteur || "").trim();
    const dateStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm");

    // Fichier binaire (ex. .xlsx) transmis en base64 par la page ; sinon contenu texte (CSV, SpreadsheetML…)
    const blob = params.contentBase64
      ? Utilities.newBlob(Utilities.base64Decode(String(params.contentBase64)), mimeType, fileName)
      : Utilities.newBlob(content, mimeType, fileName);

    const htmlBody = `
      <p>Un export a été effectué sur le CRM HECG.</p>
      <ul>
        <li><b>Type d'export :</b> ${exportType}</li>
        <li><b>Effectué par :</b> ${auteur}${emailAuteur ? " (" + emailAuteur + ")" : ""}</li>
        <li><b>Date :</b> ${dateStr}</li>
        ${rowCount ? "<li><b>Nombre de lignes :</b> " + rowCount + "</li>" : ""}
        <li><b>Fichier :</b> ${fileName}</li>
      </ul>
      <p>Le fichier exporté est joint à cet e-mail.</p>`;

    MailApp.sendEmail({
      to: "m.mokhtari@hecg.fr",
      subject: "[CRM HECG] Export " + exportType + " — " + auteur,
      htmlBody: htmlBody,
      attachments: [blob]
    });
    try { logAction_(auteur, String(params.roleAuteur || ""), "Export", exportType + " — Export", fileName, (rowCount ? rowCount + " ligne(s)" : "")); } catch (eLog) {}

    return createJsonResponse_({ success: true });
  } catch (e) {
    return createJsonResponse_({ success: false, message: "Erreur envoi export : " + e.toString() });
  }
}

// --- DATE DE CRÉATION (ETUDIANTS / PARTENARIAT) ---
// Colonne repérée par son en-tête (créée en fin de feuille si absente) : la date est
// posée une seule fois à la création, jamais réécrite par le CRM (modifiable sur Sheet).
const DATE_CREATION_HEADER = "Date création";
const DATE_CREATION_FORMAT = "dd/MM/yyyy HH:mm:ss";

function _getDateCreationCol_(ws) {
  const lastCol = Math.max(ws.getLastColumn(), 1);
  const headers = ws.getRange(1, 1, 1, lastCol).getValues()[0];
  for (let c = 0; c < headers.length; c++) {
    if (String(headers[c] || "").trim().toLowerCase() === DATE_CREATION_HEADER.toLowerCase()) return c + 1;
  }
  const col = lastCol + 1;
  if (ws.getMaxColumns() < col) ws.insertColumnsAfter(ws.getMaxColumns(), col - ws.getMaxColumns());
  ws.getRange(1, col).setValue(DATE_CREATION_HEADER);
  ws.getRange(2, col, Math.max(ws.getMaxRows() - 1, 1), 1).setNumberFormat(DATE_CREATION_FORMAT);
  return col;
}

// Place la date de création dans la ligne avant appendRow (écriture atomique, pas de setValue après coup)
function _withDateCreation_(ws, row, date) {
  const col = _getDateCreationCol_(ws);
  while (row.length < col) row.push("");
  row[col - 1] = date || new Date();
  return row;
}

// Date de création → objet Date (accepte aussi un texte « jj/mm/aaaa [hh:mm[:ss]] » saisi sur Sheet)
function _dateCreationToDate_(v) {
  if (!v) return null;
  if (v instanceof Date) return isNaN(v) ? null : v;
  const m = String(v).trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:\D+(\d{1,2}):(\d{2})(?::(\d{2}))?)?/);
  if (!m) return null;
  return new Date(+m[3], +m[2] - 1, +m[1], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0));
}

// Clé « aaaa-mm-jj » pour filtrer par période côté front (comparaison de chaînes)
function _dateCreationKey_(v) {
  const d = _dateCreationToDate_(v);
  return d ? Utilities.formatDate(d, Session.getScriptTimeZone(), "yyyy-MM-dd") : "";
}

function _formatDateCreation_(v) {
  if (!v) return "";
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), "dd/MM/yyyy 'à' HH:mm:ss");
  return String(v).trim();
}

function handleAddStudent_(p, ss) {
  const ws = getSheetSafe_(ss, "ETUDIANTS");
  const id = "ETU" + new Date().getTime().toString().slice(-5);
  
  const typoAAppliquer = String(p.forceTypo || "PROSPECT").trim().toUpperCase();
  // Référent pédagogique fixé selon la classe / le campus (positionnement.gs)
  try { const refAuto = _referentPourClasse_(p.classe, p.campus); if (refAuto) p.refPerso = refAuto; } catch (eRef) {}

  const newRow = [
    id, 
    "P@ss123", 
    p.nom, 
    p.prenom, 
    p.mail, 
    p.tel, 
    p.cv, 
    p.refPerso, 
    "", "", "", 
    p.id_ent || "",    // Correction : ID de l'entreprise
    p.id_cont || "",   // Correction : ID du tuteur
    p.statut, 
    p.classe, 
    p.faitCV || "Non", 
    p.faitLI || "Non", 
    p.entree, 
    p.sortie, 
    p.motifSortie, 
    typoAAppliquer,    // Typologie propre
    p.entreprise || "",
    p.campus || "",
    "",                // X : (non utilisé)
    "",                // Y : CV Tech (non géré à la création)
    "",                // Z : (non utilisé)
    p.mailHecg || ""   // AA : Mail HECG (adresse mail domaine)
  ];
  ws.appendRow(_withDateCreation_(ws, newRow));

  logAction_(p.idAuteur, p.roleAuteur, "Création", "Dossier étudiant", id, "A créé la fiche de " + p.prenom);
  if (p.id_ent) { _invalidatePartnersCache_(); _invalidatePartnerDetailsCache_(p.id_ent); } // affecte le compteur d'alternants de l'entreprise

  return createJsonResponse_({ success: true });
}





function handleDeleteStudent_(p, ss) {
  const targetId = String(p.id_etu || p.id || "").trim();
  if (!targetId) return createJsonResponse_({ success: false, message: "ID étudiant manquant" });
  if (!String(p.motif || "").trim()) return createJsonResponse_({ success: false, message: "Le motif de suppression est obligatoire." });
  try {
    const ws = getSheetSafe_(ss, "ETUDIANTS");
    const d = ws.getDataRange().getValues();
    for (let i = 1; i < d.length; i++) {
      if (String(d[i][0]).trim() === targetId) {
        const nomEtu = (d[i][3] || "") + " " + (d[i][2] || "");
        const classeEtu = d[i][14] || "?";
        const statutEtu = d[i][13] || "?";
        try { _archiveItem_(ss, "Etudiant", p.emailAuteur || p.idAuteur, p.motif || "", targetId, { row: d[i], nomEtudiant: nomEtu.trim(), classe: classeEtu, statut: statutEtu }); } catch(eArch) {}
        ws.deleteRow(i + 1);
        try {
          const logDetail = "A supprimé la fiche de " + nomEtu.trim() + " (Classe: " + classeEtu + ", Statut: " + statutEtu + ") — Motif : " + (p.motif || "Non précisé");
          logAction_(p.idAuteur, p.roleAuteur, "Suppression", "Dossier étudiant", targetId, logDetail);
          notifierSuppression_(p.idAuteur, p.roleAuteur, "Étudiant supprimé", nomEtu.trim() + " — Classe : " + classeEtu + " — Motif : " + (p.motif || "Non précisé"));
        } catch(eLog) {}
        _invalidatePartnersCache_();
        if (d[i][11]) _invalidatePartnerDetailsCache_(d[i][11]);
        return createJsonResponse_({ success: true });
      }
    }
    return createJsonResponse_({ success: false, message: "Étudiant introuvable (ID : " + targetId + ")" });
  } catch(e) {
    return createJsonResponse_({ success: false, message: "Erreur suppression étudiant : " + e.toString() });
  }
}

function handleStudentDetails_(params, ss) {
  const id = params.targetId;
  const isEtudiant = params.requesterRole === "Etudiant";
  // Cache par étudiant (20s) : cette fiche lit ~6 feuilles complètes à chaque ouverture,
  // ce qui rendait l'ouverture directe d'un dossier lente. Clé incluant le rôle demandeur
  // car la visibilité des notes diffère (isEtudiant filtre les notes non visibles).
  return getEntityCachedJsonResponse_('student_details', id + '_' + (isEtudiant ? 'etu' : 'staff'), 20, function() {
  const dE = getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues();
  let prof = null;
  const colDateCrea = (dE[0] || []).findIndex(h => String(h || "").trim().toLowerCase() === DATE_CREATION_HEADER.toLowerCase());
  // Colonne « Événements » (salons / JPO où l'étudiant a été rencontré — remplie par salon.html)
  const colEvts = (dE[0] || []).findIndex(h => _salonNorm_(h) === "evenements");
  for (let i = 1; i < dE.length; i++) {
    if (String(dE[i][0]).trim() === id) { 
      prof = { id: id, mdp: dE[i][1], nom: dE[i][2], prenom: dE[i][3], mail: dE[i][4], tel: dE[i][5], cv: dE[i][6], refPerso: String(dE[i][7] || "").trim(), statut: dE[i][13], classe: dE[i][14], faitCV: dE[i][15], faitLI: dE[i][16], entree: dE[i][17], sortie: dE[i][18], motif: dE[i][19], typo: dE[i][20], id_ent: dE[i][11], id_cont: dE[i][12], entreprise: dE[i][21], campus: dE[i][22], cvTech: String(dE[i][24] || ""), mailHecg: String(dE[i][26] || "").trim(), dateCreation: colDateCrea >= 0 ? _formatDateCreation_(dE[i][colDateCrea]) : "", evenements: colEvts >= 0 ? String(dE[i][colEvts] || "").split(" | ").map(x => x.trim()).filter(Boolean) : [] };
      if (!isEtudiant) { try { prof.cvSite = _rcInfoEtudiant_(dE[0], dE[i]); } catch (eCv) {} }   // audit espace recruteurs (recruteurs.gs) — réservé à l'équipe
      break;
    }
  }
  if (prof && prof.refPerso) {
    try {
      const dPerso = getPersonnelDataCached_(ss);
      for (let j = 1; j < dPerso.length; j++) {
        if (String(dPerso[j][0] || "").trim() === prof.refPerso) {
          prof.referent = { nom: dPerso[j][1] || "", prenom: dPerso[j][2] || "", mail: dPerso[j][6] || "" };
          break;
        }
      }
    } catch(eRef) {}
  }
  const idUpper = String(id).trim().toUpperCase();
  const allNotes = getSheetSafe_(ss, "Carnet_route").getDataRange().getValues().filter(r => String(r[0]).trim().toUpperCase() === idUpper);
  const notes = allNotes
    .filter(r => !isEtudiant || r[4] !== false)
    .map(r => ({ auteur: r[1], date: r[2], texte: r[3], visible: r[4] !== false }));

  // --- RÉCUPÉRATION DES OFFRES PARTAGÉES ---
  const dP = getSheetSafe_(ss, "PARTAGES").getDataRange().getValues();
  const dO = getSheetSafe_(ss, "OFFRES").getDataRange().getValues();
  const offersMap = {};
  // Perf : on ne classe (alternance / stage…) que les offres partagées à cet étudiant,
  // et non toute la feuille OFFRES à chaque ouverture de dossier.
  const _idxEtuPre = _indexEtudiantsPourPartages_(dE), _idPre = String(id).trim().toUpperCase(), _offresEtu = {};
  for (let s = 1; s < dP.length; s++) if (String(_resoudreEtuPartage_(_idxEtuPre, dP[s][0]) || "").toUpperCase() === _idPre) _offresEtu[String(dP[s][1] || "").trim()] = true;
  for(let j=1; j<dO.length; j++) {
    if (!_offresEtu[String(dO[j][0]).trim()]) continue;
    // Colonne J (index 9) = Qualité (Vérifiée/À qualifier/Obsolète) ; colonne B = lien à jour.
    offersMap[String(dO[j][0]).trim()] = { poste: dO[j][14], ent: dO[j][4], url: dO[j][1], qualite: dO[j][9],
      alt: _classerContratOffre_(dO[j][0], dO[j][3], dO[j][14], dO[j][15], dO[j][6]) };
  }
  // Toutes les offres partagées sont affichées (y compris obsolètes, signalées « expirées ») :
  // les masquer faisait disparaître du dossier des offres annoncées dans la relance hebdo.
  // Le rattachement passe par _resoudreEtuPartage_ (ID insensible à la casse + partages « EXT-mail »).
  const idxEtu = _idxEtuPre;
  const idNorm = _idPre;
  const vus = {};
  const studentOffers = [];
  for (let s = 1; s < dP.length; s++) {
    if (String(_resoudreEtuPartage_(idxEtu, dP[s][0]) || "").toUpperCase() !== idNorm) continue;
    const idOffre = String(dP[s][1] || "").trim();
    if (!idOffre || vus[idOffre]) continue;
    vus[idOffre] = true;
    const info = offersMap[idOffre];
    studentOffers.push({
      id: idOffre, poste: info ? (info.poste || "Offre sans intitulé") : "Offre retirée", entreprise: info ? (info.ent || "-") : "-",
      url: info ? info.url : "", etat: dP[s][3], qualite: info ? info.qualite : "", alt: info ? info.alt : null,
      expiree: !info || String(info.qualite || "").trim() === "Obsolète",
      datePartage: dP[s][2] instanceof Date ? Utilities.formatDate(dP[s][2], Session.getScriptTimeZone(), "dd/MM/yyyy") : "",
      ts: (dP[s][2] instanceof Date && !isNaN(dP[s][2])) ? dP[s][2].getTime() : 0, rang: s
    });
  }
  // Offres actives en premier, puis les plus récemment partagées en haut (à date égale : ligne la plus récente)
  studentOffers.sort((a, b) => (a.expiree !== b.expiree) ? (a.expiree ? 1 : -1) : (b.ts - a.ts) || (b.rang - a.rang));

  // Historique entreprises depuis ANCIENS_ALTERNANTS
  const alternanceHistory = [];
  try {
    const wsA = ss.getSheetByName("ANCIENS_ALTERNANTS");
    if (wsA && wsA.getLastRow() > 1) {
      const dA = wsA.getDataRange().getValues();
      const dPart = getSheetSafe_(ss, "PARTENARIAT").getDataRange().getValues();
      // Map entreprise : idEnt → {nom, contact}
      const entMap = {}, contactMap = {};
      for (let i = 1; i < dPart.length; i++) {
        const eid = String(dPart[i][1]||"").trim().toUpperCase();
        if (eid && !entMap[eid])  entMap[eid] = String(dPart[i][2]||"").trim();
        if (eid && !contactMap[eid]) contactMap[eid] = {
          nom:   String(dPart[i][4]||"")+" "+String(dPart[i][3]||""),
          tel:   String(dPart[i][5]||"").trim(),
          mail:  String(dPart[i][6]||"").trim(),
          poste: String(dPart[i][13]||"").trim()
        };
      }
      for (let k = 1; k < dA.length; k++) {
        if (String(dA[k][2]||"").trim() !== id) continue;
        const status = String(dA[k][6]||"").trim();
        if (status === "Erreur") continue;
        const idEnt = String(dA[k][1]||"").trim().toUpperCase();
        // Nom entreprise : priorité colonne 7 (stockée), sinon lookup PARTENARIAT
        const nomEnt = String(dA[k][7]||"").trim() || entMap[idEnt] || idEnt;
        const contact = contactMap[idEnt] || null;
        let dateStr = "";
        if (dA[k][5]) {
          try { dateStr = Utilities.formatDate(new Date(dA[k][5]), Session.getScriptTimeZone(), "dd/MM/yyyy"); } catch(e) { dateStr = String(dA[k][5]); }
        }
        alternanceHistory.push({
          id:          String(dA[k][0]),
          entreprise:  nomEnt,
          idEntreprise: idEnt,
          dateDepart:  dateStr,
          status:      status,
          classe:      String(dA[k][8]||"").trim(),
          campus:      String(dA[k][9]||"").trim(),
          motif:       String(dA[k][10]||"").trim(),
          contact:     contact ? contact.nom.trim() : "",
          contactTel:  contact ? contact.tel : "",
          contactMail: contact ? contact.mail : "",
          contactPoste:contact ? contact.poste : ""
        });
      }
    }
  } catch(eH) {}

  // --- Suivi des candidatures (onglet TSUIVI) ---
  let suiviCandidatures = [];
  try {
    const dTS = _getTsuiviSheet_(ss).getDataRange().getValues();
    for (let t = 1; t < dTS.length; t++) {
      if (String(dTS[t][0] || "").trim() !== String(id).trim()) continue;
      suiviCandidatures.push(_tsRowToObj_(dTS[t], t + 1));
    }
    suiviCandidatures.sort((a, b) => {
      const da = a.priseContact || "0", db = b.priseContact || "0";
      if (da !== db) return da < db ? 1 : -1;
      return b._row - a._row;
    });
  } catch (eTS) { /* onglet TSUIVI absent : section masquée côté front */ }

  return createJsonResponse_({ success: true, profil: prof, notes: notes.reverse(), offres: studentOffers, alternanceHistory: alternanceHistory, suiviCandidatures: suiviCandidatures, suiviTypes: TSUIVI_TYPES_CANDIDATURE });
  });
}

// --- RATTACHEMENT DES PARTAGES D'OFFRES (onglet PARTAGES, col A) À UN ÉTUDIANT ---
// La col A contient normalement l'ID étudiant, mais un partage « liste de mails » enregistre
// « EXT-<mail> » quand le mail n'a pas été reconnu au moment du partage (mail modifié depuis,
// mail HECG utilisé, casse différente...). On résout donc : ID (insensible à la casse), puis mail.
function _indexEtudiantsPourPartages_(dataEtu) {
  const idx = { byId: {}, byMail: {} };
  for (let i = 1; i < dataEtu.length; i++) {
    const id = String(dataEtu[i][0] || "").trim();
    if (!id) continue;
    idx.byId[id.toUpperCase()] = id;
    [dataEtu[i][4], dataEtu[i][26]].forEach(function(m) {
      const mail = String(m || "").trim().toLowerCase();
      if (mail.indexOf("@") > 0 && !idx.byMail[mail]) idx.byMail[mail] = id;
    });
  }
  return idx;
}

// Retourne l'ID étudiant réel d'une valeur de la col A de PARTAGES, ou null si orphelin
function _resoudreEtuPartage_(idx, raw) {
  const v = String(raw || "").trim();
  if (!v) return null;
  if (idx.byId[v.toUpperCase()]) return idx.byId[v.toUpperCase()];
  const mail = v.replace(/^EXT-/i, "").trim().toLowerCase();
  if (mail.indexOf("@") > 0 && idx.byMail[mail]) return idx.byMail[mail];
  return null;
}

/**
 * CONTRÔLE + RÉPARATION RÉTROACTIVE DES PARTAGES D'OFFRES
 * À exécuter depuis l'éditeur Apps Script (▶ Exécuter). Par défaut : contrôle seul (aucune écriture).
 *   reparerPartagesOffres_()       → rapport dans les journaux d'exécution + mail à m.mokhtari@hecg.fr
 *   reparerPartagesOffresAppliquer_() → applique les corrections :
 *     - col A « EXT-mail » / casse différente → remplacée par le vrai ID étudiant ;
 *     - doublons (même étudiant + même offre) supprimés (on garde « Postulée » si présent) ;
 *     - col N (État) des offres partagées remise à « Partagée » si elle avait été écrasée.
 * Les partages orphelins (étudiant ou offre introuvable) ne sont jamais supprimés : ils sont listés.
 */
function reparerPartagesOffres_(appliquer) {
  appliquer = appliquer === true;
  const ss = SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ");
  const wsP = getSheetSafe_(ss, "PARTAGES");
  const dP = wsP.getDataRange().getValues();
  const dE = getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues();
  const wsO = getSheetSafe_(ss, "OFFRES");
  const dO = wsO.getDataRange().getValues();
  const idx = _indexEtudiantsPourPartages_(dE);
  const offreRow = {};
  for (let j = 1; j < dO.length; j++) { const k = String(dO[j][0] || "").trim(); if (k) offreRow[k] = j; }

  const rapport = { total: 0, ok: 0, idCorrige: [], doublons: 0, etuOrphelin: [], offreOrpheline: [], expirees: 0, etatRemis: 0 };
  const garde = {};          // "ID|offre" → index de la ligne conservée
  const aSupprimer = [];     // index de lignes (doublons)
  const nouveauxIds = {};    // index ligne → ID corrigé
  const etudiantsTouches = {};

  for (let i = 1; i < dP.length; i++) {
    const raw = String(dP[i][0] || "").trim(), idOffre = String(dP[i][1] || "").trim();
    if (!raw && !idOffre) continue;
    rapport.total++;
    const idEtu = _resoudreEtuPartage_(idx, raw);
    if (!idEtu) { rapport.etuOrphelin.push("Ligne " + (i + 1) + " : « " + raw + " » → offre " + idOffre); continue; }
    if (offreRow[idOffre] === undefined) rapport.offreOrpheline.push("Ligne " + (i + 1) + " : " + idEtu + " → offre " + idOffre + " (introuvable dans OFFRES)");
    else if (String(dO[offreRow[idOffre]][9] || "").trim() === "Obsolète") rapport.expirees++;
    if (raw !== idEtu) { nouveauxIds[i] = idEtu; rapport.idCorrige.push("Ligne " + (i + 1) + " : « " + raw + " » → " + idEtu); }
    etudiantsTouches[idEtu] = true;
    const key = idEtu.toUpperCase() + "|" + idOffre;
    if (garde[key] !== undefined) {
      rapport.doublons++;
      // On garde la ligne « Postulée » si l'une des deux l'est
      if (String(dP[i][3]).trim() === "Postulée" && String(dP[garde[key]][3]).trim() !== "Postulée") { aSupprimer.push(garde[key]); garde[key] = i; }
      else aSupprimer.push(i);
      continue;
    }
    garde[key] = i;
    rapport.ok++;
  }

  // Offres partagées dont l'État (col N) n'est plus « Partagée »
  const offresAvecPartage = {};
  Object.keys(garde).forEach(function(k) { offresAvecPartage[k.split("|")[1]] = true; });
  const etatsARemettre = Object.keys(offresAvecPartage).filter(function(o) {
    return offreRow[o] !== undefined && String(dO[offreRow[o]][13] || "").indexOf("Partagée") === -1;
  });
  rapport.etatRemis = etatsARemettre.length;

  if (appliquer) {
    Object.keys(nouveauxIds).forEach(function(i) { wsP.getRange(+i + 1, 1).setValue(nouveauxIds[i]); });
    aSupprimer.sort(function(a, b) { return b - a; }).forEach(function(i) { wsP.deleteRow(i + 1); });
    etatsARemettre.forEach(function(o) { wsO.getRange(offreRow[o] + 1, 14).setValue("Partagée"); });
    Object.keys(etudiantsTouches).forEach(function(id) { _invalidateStudentDetailsCache_(id); });
    _invalidateOffresCache_();
  }

  const lignes = [
    (appliquer ? "RÉPARATION APPLIQUÉE" : "CONTRÔLE (aucune modification)") + " — partages d'offres",
    "Partages analysés : " + rapport.total,
    "Partages valides (affichés dans un dossier étudiant) : " + rapport.ok + " — dont " + rapport.expirees + " sur des offres obsolètes (affichées « expirées »)",
    "IDs étudiants " + (appliquer ? "corrigés" : "à corriger") + " (EXT-mail / casse) : " + rapport.idCorrige.length,
    "Doublons " + (appliquer ? "supprimés" : "à supprimer") + " : " + rapport.doublons,
    "Offres partagées dont l'État " + (appliquer ? "a été remis" : "est à remettre") + " à « Partagée » : " + rapport.etatRemis,
    "Partages orphelins — étudiant introuvable : " + rapport.etuOrphelin.length,
    "Partages orphelins — offre introuvable : " + rapport.offreOrpheline.length,
    ""
  ].concat(rapport.idCorrige.length ? ["— IDs corrigés —"].concat(rapport.idCorrige) : [])
   .concat(rapport.etuOrphelin.length ? ["— Étudiant introuvable (non modifiés) —"].concat(rapport.etuOrphelin) : [])
   .concat(rapport.offreOrpheline.length ? ["— Offre introuvable (non modifiés) —"].concat(rapport.offreOrpheline) : []);
  const texte = lignes.join("\n");
  Logger.log(texte);
  try { MailApp.sendEmail("m.mokhtari@hecg.fr", "[CRM] " + (appliquer ? "Réparation" : "Contrôle") + " des partages d'offres", texte); } catch (eMail) { Logger.log("Mail rapport non envoyé : " + eMail); }
  return rapport;
}
function reparerPartagesOffresAppliquer_() { return reparerPartagesOffres_(true); }

// Invalide le cache de handleStudentDetails_ pour un étudiant précis (les deux variantes
// de clé, vue staff et vue étudiant, puisqu'on ne sait pas laquelle est en cache).
function _invalidateStudentDetailsCache_(id) {
  if (!id) return;
  bumpEntityCacheVersion_('student_details', id + '_etu');
  bumpEntityCacheVersion_('student_details', id + '_staff');
}

// NB : les écritures d'un étudiant dans son propre dossier (carnet de route, suivi de
// candidatures...) ne déclenchent plus d'alerte mail (décision direction — trop de bruit).
// Chaque écriture reste tracée via logAction_() dans HISTORIQUE ; elle est visible dans
// l'onglet Historique (panneau "Activité étudiants") et resynthétisée chaque jour dans
// le rapport Top 10 envoyé à polepedagogique@hecg.fr — voir sendRapportActiviteEtudiantsAuto().

function handleAddNote_(p, ss) {
  const visibleEtudiant = p.visibleEtudiant !== false;
  getSheetSafe_(ss, "Carnet_route").appendRow([p.targetId, p.idAuteur || "Inconnu", new Date(), p.contenu, visibleEtudiant]);
  const apercu = p.contenu ? String(p.contenu).substring(0, 80) + (p.contenu.length > 80 ? "…" : "") : "";
  logAction_(p.idAuteur, p.roleAuteur, "Création", "Carnet de route", p.targetId, "Note ajoutée : « " + apercu + " »");
  _invalidateStudentDetailsCache_(p.targetId);

  // Note : plus d'alerte mail au référent quand c'est l'étudiant qui écrit (voir
  // logAction_ ci-dessus + panneau "Activité étudiants" de l'Historique).

  // Si c'est un responsable qui écrit ET que la note est visible par l'étudiant, on notifie l'étudiant
  if (!p.isStudentNote && visibleEtudiant) {
    try {
      const dE = getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues();
      const dP = getPersonnelDataCached_(ss);

      // 1. Trouver l'email de l'étudiant cible
      let mailEtu = null;
      for (let i = 1; i < dE.length; i++) {
        if (String(dE[i][0]).trim() === String(p.targetId).trim()) {
          mailEtu = String(dE[i][4] || "").trim();
          break;
        }
      }

      // 2. Trouver le nom complet + email du responsable auteur
      let nomRefComplet = p.idAuteur || "Votre référent";
      let mailRefComplet = null;
      for (let j = 1; j < dP.length; j++) {
        const staffNom = (String(dP[j][2] || "") + " " + String(dP[j][1] || "")).trim();
        const staffEmail = String(dP[j][6] || "").trim();
        if (staffNom.toLowerCase() === (p.idAuteur || "").toLowerCase() && staffEmail.includes("@")) {
          nomRefComplet = staffNom;
          mailRefComplet = staffEmail;
          break;
        }
      }

      if (mailEtu && mailEtu.includes("@")) {
        const referentInfo = mailRefComplet
          ? `${nomRefComplet} (<a href="mailto:${mailRefComplet}">${mailRefComplet}</a>)`
          : nomRefComplet;
        const subject = "[HECG] Nouvelle note dans votre carnet d'échange";
        const body = `<div style="font-family:Arial,sans-serif;padding:20px;border:1px solid #eee;border-radius:10px;max-width:560px;">
          <h2 style="color:#1A4E8A;margin-top:0;">📝 Carnet d'échange HECG</h2>
          <p>Votre référent <strong>${referentInfo}</strong> a ajouté une note à votre carnet d'échange.</p>
          <p style="margin-top:20px;">Si vous n'avez pas accès à votre espace étudiant, demandez-lui directement vos identifiants.</p>
          <hr style="border:none;border-top:1px solid #eee;margin:20px 0;">
          <p style="font-size:11px;color:#aaa;">HECG — Espace étudiant. Ne pas répondre directement à cet e-mail.</p>
        </div>`;
        GmailApp.sendEmail(mailEtu, subject, "", { htmlBody: body, from: SENDER_EMAIL });
        try { logMailDetail_(SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ"), { auteur: p.idAuteur || "Référent", categorie: "Échange étudiant", sousCat: "Carnet de route — notif. étudiant", objet: subject, destinataires: [mailEtu], corps: body, sourceId: p.targetId || "" }); } catch(eLog) {}
      }
    } catch(eNotif) { console.error("Erreur notif etudiant : " + eNotif.toString()); }
  }

  return createJsonResponse_({ success: true });
}

// ==========================================
// SUIVI DES CANDIDATURES — onglet TSUIVI
// Un tableau de suivi de recherche d'alternance par étudiant.
// L'étudiant remplit / met à jour ses lignes ; les référents suivent.
// Colonnes : A id_etu | B prise de contact | C type candidature | D société
//   | E activité | F interlocuteur | G fonction/poste | H coordonnées
//   | I suivi & relances (journal JSON) | J réponses/remarques (journal JSON)
//   | K déplacement physique (Oui/Non) | L id_ligne | M créée le | N MAJ le | O créée par
// ==========================================
var TSUIVI_TYPES_CANDIDATURE = ["Spontanée", "Offre reçu HECG", "Offre internet", "Bouche à oreille"];

function _getTsuiviSheet_(ss) {
  var ws = ss.getSheetByName("TSUIVI") || ss.getSheetByName("Tsuivi") || ss.getSheetByName("tsuivi");
  if (!ws) throw new Error("Onglet 'TSUIVI' introuvable.");
  // Garantit les colonnes techniques L–O (id_ligne, dates, auteur) même si le
  // tableau créé à la main s'arrête à la colonne K.
  if (ws.getMaxColumns() < 15) ws.insertColumnsAfter(ws.getMaxColumns(), 15 - ws.getMaxColumns());
  if (ws.getLastRow() === 0) {
    ws.getRange(1, 1, 1, 15).setValues([[
      "id_etu", "PRISE DE CONTACT", "TYPE DE CANDIDATURE", "NOM DE LA SOCIÉTÉ", "ACTIVITÉ",
      "INTERLOCUTEUR", "FONCTION / POSTE", "COORDONNÉES", "SUIVI ET RELANCES", "RÉPONSES / REMARQUES",
      "DÉPLACEMENT PHYSIQUE", "id_ligne", "Créée le", "Dernière MAJ", "Créée par"
    ]]);
    ws.setFrozenRows(1);
  }
  return ws;
}

/**
 * À exécuter UNE SEULE FOIS depuis l'éditeur Apps Script.
 * Pose l'en-tête, fige la 1re ligne et installe les menus déroulants
 * de l'onglet TSUIVI (colonne C : type de candidature, colonne K : Oui/Non).
 */
function setupTsuiviSheet() {
  var ss = SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ");
  var ws = ss.getSheetByName("TSUIVI") || ss.insertSheet("TSUIVI");
  ws.getRange(1, 1, 1, 15).setValues([[
    "id_etu", "PRISE DE CONTACT", "TYPE DE CANDIDATURE", "NOM DE LA SOCIÉTÉ", "ACTIVITÉ",
    "INTERLOCUTEUR", "FONCTION / POSTE", "COORDONNÉES", "SUIVI ET RELANCES", "RÉPONSES / REMARQUES",
    "DÉPLACEMENT PHYSIQUE", "id_ligne", "Créée le", "Dernière MAJ", "Créée par"
  ]]);
  ws.setFrozenRows(1);
  ws.getRange(1, 1, 1, 15).setFontWeight("bold").setBackground("#1A4E8A").setFontColor("#ffffff");
  var maxRows = Math.max(ws.getMaxRows() - 1, 1);
  ws.getRange(2, 3, maxRows, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(TSUIVI_TYPES_CANDIDATURE, true).setAllowInvalid(false).build()
  );
  ws.getRange(2, 11, maxRows, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(["Non", "Oui"], true).setAllowInvalid(false).build()
  );
  Logger.log("Onglet TSUIVI prêt.");
}

function _tsParseJournal_(raw) {
  var s = String(raw == null ? "" : raw).trim();
  if (!s) return [];
  try {
    var v = JSON.parse(s);
    if (Array.isArray(v)) return v.filter(function(e) { return e && (e.texte || e.message); })
      .map(function(e) { return { date: String(e.date || ""), auteur: String(e.auteur || ""), texte: String(e.texte || e.message || "") }; });
  } catch (e) {}
  // Cellule remplie à la main (texte libre) → une entrée "historique"
  return [{ date: "", auteur: "", texte: s }];
}

function _tsFmtDate_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), "yyyy-MM-dd");
  return String(v == null ? "" : v).trim();
}

function _tsNormDeplacement_(v) {
  return String(v || "").trim().toLowerCase().indexOf("oui") === 0 ? "Oui" : "Non";
}

function _tsRowToObj_(row, rowNumber) {
  return {
    id:            String(row[11] || "").trim() || ("TSR-" + rowNumber),
    id_etu:        String(row[0] || "").trim(),
    priseContact:  _tsFmtDate_(row[1]),
    type:          String(row[2] || "").trim(),
    societe:       String(row[3] || "").trim(),
    activite:      String(row[4] || "").trim(),
    interlocuteur: String(row[5] || "").trim(),
    fonction:      String(row[6] || "").trim(),
    coordonnees:   String(row[7] || "").trim(),
    suivi:         _tsParseJournal_(row[8]),
    reponses:      _tsParseJournal_(row[9]),
    deplacement:   _tsNormDeplacement_(row[10]),
    creeLe:        _tsFmtDate_(row[12]),
    majLe:         row[13] instanceof Date ? Utilities.formatDate(row[13], Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm") : String(row[13] || ""),
    _row:          rowNumber
  };
}

// Un étudiant (rôle validé par token) ne peut agir que sur SES lignes ; tout le staff peut tout.
// Ces routes ne sont pas publiques : l'appelant est donc déjà authentifié (session ou
// personnel connu). Tout ce qui n'est pas explicitement "Etudiant" est du staff.
function _tsIsStaff_(p) {
  var role = String(p.roleAuteurValide || p.roleAuteur || "").trim();
  return role !== "Etudiant";
}
function _tsCanAccess_(p, idEtu) {
  if (_tsIsStaff_(p)) return true;
  var mine = String(p.refAuteur || "").trim();
  return mine !== "" && mine === String(idEtu || "").trim();
}

function _tsAuteurLabel_(p) {
  if (_tsIsStaff_(p)) return String(p.nomAuteur || p.idAuteur || "Référent");
  return String(p.nomAuteur || p.idAuteur || "Étudiant");
}

function handleGetSuiviCandidatures_(p, ss) {
  try {
    var targetId = String(p.targetId || p.refAuteur || "").trim();
    if (!targetId) return createJsonResponse_({ success: false, message: "Étudiant non précisé." });
    if (!_tsCanAccess_(p, targetId)) return createJsonResponse_({ success: false, message: "Accès refusé." });

    var ws = _getTsuiviSheet_(ss);
    var data = ws.getDataRange().getValues();
    var rows = [];
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0] || "").trim() !== targetId) continue;
      rows.push(_tsRowToObj_(data[i], i + 1));
    }
    // Plus récentes en premier (par date de prise de contact puis ligne)
    rows.sort(function(a, b) {
      var da = a.priseContact || "0", db = b.priseContact || "0";
      if (da !== db) return da < db ? 1 : -1;
      return b._row - a._row;
    });
    return createJsonResponse_({ success: true, data: rows, types: TSUIVI_TYPES_CANDIDATURE });
  } catch (e) {
    return createJsonResponse_({ success: false, message: "Erreur : " + e.toString() });
  }
}

function handleAddSuiviCandidature_(p, ss) {
  try {
    var targetId = String(p.targetId || p.refAuteur || "").trim();
    if (!targetId) return createJsonResponse_({ success: false, message: "Étudiant non précisé." });
    if (!_tsCanAccess_(p, targetId)) return createJsonResponse_({ success: false, message: "Accès refusé." });

    var lock = _tsLock_();
    var ws = _getTsuiviSheet_(ss);
    var idLigne = "TS-" + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyyMMdd-HHmmss") + "-" + Math.floor(Math.random() * 900 + 100);
    var type = TSUIVI_TYPES_CANDIDATURE.indexOf(String(p.type || "").trim()) >= 0 ? String(p.type).trim() : "";
    var now = new Date();

    var ligne = [
      targetId,
      String(p.priseContact || ""),
      type,
      String(p.societe || "").trim(),
      String(p.activite || "").trim(),
      String(p.interlocuteur || "").trim(),
      String(p.fonction || "").trim(),
      String(p.coordonnees || "").trim(),
      "[]",
      "[]",
      _tsNormDeplacement_(p.deplacement),
      idLigne,
      now,
      now,
      _tsAuteurLabel_(p)
    ];
    ws.appendRow(ligne);
    var rowNum = ws.getLastRow();
    lock.releaseLock();

    _invalidateStudentDetailsCache_(targetId);
    logAction_(p.idAuteur, p.roleAuteur, "Création", "Suivi candidatures", targetId,
      "Nouvelle candidature : " + (String(p.societe || "").trim() || "sans société"));
    return createJsonResponse_({ success: true, id: idLigne, item: _tsRowToObj_(ligne, rowNum) });
  } catch (e) {
    return createJsonResponse_({ success: false, message: "Erreur : " + e.toString() });
  }
}

function _tsFindRowByIdLigne_(ws, idLigne) {
  var data = ws.getDataRange().getValues();
  var needle = String(idLigne || "").trim();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][11] || "").trim() === needle) return { rowNumber: i + 1, row: data[i] };
  }
  // Ligne saisie directement dans la feuille (colonne L vide) : l'appli l'identifie « TSR-<n° de ligne> ».
  // Sans ce repli, modifier / supprimer / annoter ces lignes échouait (« Ligne introuvable »).
  var m = needle.match(/^TSR-(\d+)$/);
  if (m) {
    var n = Number(m[1]);
    if (n >= 2 && n <= data.length && !String(data[n - 1][11] || "").trim()) {
      var nouvelId = "TS-" + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyyMMdd-HHmmss") + "-" + Math.floor(Math.random() * 900 + 100);
      ws.getRange(n, 12).setValue(nouvelId);
      data[n - 1][11] = nouvelId;
      return { rowNumber: n, row: data[n - 1], nouvelId: nouvelId };
    }
  }
  return null;
}
function _tsLock_() { var l = LockService.getScriptLock(); l.waitLock(15000); return l; }

function handleUpdateSuiviCandidature_(p, ss) {
  try {
    var lock = _tsLock_();
    var ws = _getTsuiviSheet_(ss);
    var found = _tsFindRowByIdLigne_(ws, p.id);
    if (!found) { lock.releaseLock(); return createJsonResponse_({ success: false, message: "Ligne introuvable." }); }
    var idEtu = String(found.row[0] || "").trim();
    if (!_tsCanAccess_(p, idEtu)) { lock.releaseLock(); return createJsonResponse_({ success: false, message: "Accès refusé." }); }

    // Champs structurés modifiables (les deux journaux ont leur propre route).
    var map = {
      priseContact: 2, type: 3, societe: 4, activite: 5,
      interlocuteur: 6, fonction: 7, coordonnees: 8, deplacement: 11
    };
    var changed = [];
    Object.keys(map).forEach(function(k) {
      if (!(k in p)) return;
      var col = map[k];
      var val = p[k];
      if (k === "type") val = TSUIVI_TYPES_CANDIDATURE.indexOf(String(val || "").trim()) >= 0 ? String(val).trim() : "";
      if (k === "deplacement") val = _tsNormDeplacement_(val);
      else val = String(val == null ? "" : val).trim();
      found.row[col - 1] = val;
      changed.push(k);
    });
    if (changed.length === 0) { lock.releaseLock(); return createJsonResponse_({ success: false, message: "Rien à mettre à jour." }); }

    // Perf : B-H en une seule écriture (au lieu d'une écriture par champ) ; K à part (I-J = journaux, non touchés)
    var majLe = new Date();
    if (changed.some(function(k) { return k !== "deplacement"; })) ws.getRange(found.rowNumber, 2, 1, 7).setValues([found.row.slice(1, 8)]);
    if (changed.indexOf("deplacement") !== -1) ws.getRange(found.rowNumber, 11).setValue(found.row[10]);
    ws.getRange(found.rowNumber, 14).setValue(majLe); // Dernière MAJ
    found.row[13] = majLe;
    lock.releaseLock();
    _invalidateStudentDetailsCache_(idEtu);
    logAction_(p.idAuteur, p.roleAuteur, "Modification", "Suivi candidatures", idEtu,
      "Candidature « " + (String(found.row[3] || "").trim() || p.id) + " » — champs : " + changed.join(", "));
    return createJsonResponse_({ success: true, item: _tsRowToObj_(found.row, found.rowNumber) });
  } catch (e) {
    return createJsonResponse_({ success: false, message: "Erreur : " + e.toString() });
  }
}

function handleDeleteSuiviCandidature_(p, ss) {
  try {
    var lock = _tsLock_();
    var ws = _getTsuiviSheet_(ss);
    var found = _tsFindRowByIdLigne_(ws, p.id);
    if (!found) { lock.releaseLock(); return createJsonResponse_({ success: false, message: "Ligne introuvable." }); }
    var idEtu = String(found.row[0] || "").trim();
    if (!_tsCanAccess_(p, idEtu)) { lock.releaseLock(); return createJsonResponse_({ success: false, message: "Accès refusé." }); }

    var nomSoc = String(found.row[3] || "").trim();
    ws.deleteRow(found.rowNumber);
    lock.releaseLock();
    _invalidateStudentDetailsCache_(idEtu);
    logAction_(p.idAuteur, p.roleAuteur, "Suppression", "Suivi candidatures", idEtu,
      "Candidature supprimée : " + (nomSoc || p.id));
    return createJsonResponse_({ success: true });
  } catch (e) {
    return createJsonResponse_({ success: false, message: "Erreur : " + e.toString() });
  }
}

// Ajoute une entrée horodatée dans l'un des deux journaux (colonne I ou J).
function handleAddSuiviCandidatureNote_(p, ss) {
  try {
    var texte = String(p.texte || "").trim();
    if (!texte) return createJsonResponse_({ success: false, message: "Message vide." });
    var lock = _tsLock_();
    var ws = _getTsuiviSheet_(ss);
    var found = _tsFindRowByIdLigne_(ws, p.id);
    if (!found) { lock.releaseLock(); return createJsonResponse_({ success: false, message: "Ligne introuvable." }); }
    var idEtu = String(found.row[0] || "").trim();
    if (!_tsCanAccess_(p, idEtu)) { lock.releaseLock(); return createJsonResponse_({ success: false, message: "Accès refusé." }); }

    var champ = String(p.champ || "suivi").trim().toLowerCase();
    var col = (champ === "reponses" || champ === "réponses") ? 10 : 9; // J ou I
    var journal = _tsParseJournal_(found.row[col - 1]);
    journal.push({
      date:   Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm"),
      auteur: _tsAuteurLabel_(p),
      texte:  texte
    });
    ws.getRange(found.rowNumber, col).setValue(JSON.stringify(journal));
    ws.getRange(found.rowNumber, 14).setValue(new Date());
    lock.releaseLock();
    _invalidateStudentDetailsCache_(idEtu);
    logAction_(p.idAuteur, p.roleAuteur, "Création", "Suivi candidatures", idEtu,
      (col === 10 ? "Réponse/remarque" : "Relance") + " sur « " + (String(found.row[3] || "").trim() || p.id) + " »");
    return createJsonResponse_({ success: true, journal: journal, nouvelId: found.nouvelId || "" });
  } catch (e) {
    return createJsonResponse_({ success: false, message: "Erreur : " + e.toString() });
  }
}

function handleUploadCV_(p, ss) {
  const folderId = (p.userId === 'FLYER' || p.userId === 'PJ') ? FOLDER_ID_COM : FOLDER_ID_CV;
  const file = DriveApp.getFolderById(folderId).createFile(Utilities.newBlob(Utilities.base64Decode(p.base64Data), p.mimeType, p.fileName)); 
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); 
  if (p.userId !== 'FLYER' && p.userId !== 'PJ') {
    const ws = getSheetSafe_(ss, "ETUDIANTS"); const d = ws.getDataRange().getValues(); 
    for (let i = 1; i < d.length; i++) if (String(d[i][0]) === p.userId) { ws.getRange(i+1, 7).setValue(file.getUrl()); break; }
  }
  const typeDoc = (p.userId === 'FLYER' || p.userId === 'PJ') ? "Document com" : "CV";
  logAction_(p.idAuteur, p.roleAuteur, "Création", "Documents", p.userId || p.targetId, "Fichier uploadé : " + p.fileName + " (" + typeDoc + ")");
  if (p.userId !== 'FLYER' && p.userId !== 'PJ') _invalidateStudentDetailsCache_(p.userId);
  return createJsonResponse_({ success: true, url: file.getUrl() });
}

// ==========================================
// STATISTIQUES & B2B
// ==========================================
function handleGetStats_(params, ss) {
  // Réponse indépendante de l'utilisateur : mise en cache 30s (endpoint public très sollicité).
  return getCachedJsonResponse_('stats_v1', 30, function() {
    const dE = getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues();
    const dP = getSheetSafe_(ss, "Partenariat").getDataRange().getValues();
    const dO = getSheetSafe_(ss, "OFFRES").getDataRange().getValues();
    const stats = { inscrits: [], preinscrits: [], prospects: [], sorties: [], partenaires_avec: [], partenaires_sans: [], offres_actives: [], offres_non_partagees: [], offres_non_postulees: [] };
    const entAccueil = new Set(); const today = new Date(); today.setHours(0,0,0,0);
    for (let i = 1; i < dE.length; i++) {
      if (!dE[i][0]) continue;
      const typo = String(dE[i][20] || "PROSPECT").trim();
      const typoLow = typo.toLowerCase();
      const aAlt = String(dE[i][13]).toLowerCase().includes("alternance");
      if (aAlt && dE[i][21]) entAccueil.add(String(dE[i][21]).toLowerCase().trim());

      const etuObj = { id: dE[i][0], nom: dE[i][2] + " " + dE[i][3], classe: dE[i][14], aAlternance: aAlt, motif: dE[i][19], email: dE[i][4], campus: dE[i][22], statut: String(dE[i][13]||"") };

      if (typoLow.includes("sorti") || typoLow.includes("refus")) stats.sorties.push(etuObj);
      else if (typoLow === "prospect") stats.prospects.push(etuObj);
      else if (typoLow.includes("préin")) stats.preinscrits.push(etuObj);
      else stats.inscrits.push(etuObj);
    }
    const ents = {};
    for (let j = 1; j < dP.length; j++) if (dP[j][2]) {
      const n = String(dP[j][2]).toLowerCase().trim();
      if (!ents[n]) ents[n] = { nom: dP[j][2], nbContacts: 1 }; else ents[n].nbContacts++;
    }
    for (const k in ents) { if (entAccueil.has(k)) stats.partenaires_avec.push(ents[k]); else stats.partenaires_sans.push(ents[k]); }
    return createJsonResponse_({ success: true, data: stats });
  });
}

// Invalide le cache de handleGetPartners_ après toute écriture affectant Partenariat/
// contacts/alternants (entreprises, contacts, liens étudiant↔entreprise, échanges, alertes).
function _invalidatePartnersCache_() {
  try { CacheService.getScriptCache().remove('partners_v1'); } catch(e) {}
}

function handleGetPartners_(params, ss) {
  // Réponse identique pour tout le monde : mise en cache 20s. Cet endpoint n'avait
  // aucun cache alors qu'il recalcule scores/alternants/échanges sur 4 feuilles à
  // chaque appel — cause probable de la lenteur de chargement de la base entreprise.
  return getCachedJsonResponse_('partners_v1', 20, function() {
  const wsP = getSheetSafe_(ss, "Partenariat"); const wsE = getSheetSafe_(ss, "ETUDIANTS");
  const dP = wsP.getDataRange().getValues(); const dE = wsE.getDataRange().getValues();
  const _cabActivite_ = (dP[0] || []).map(h => String(h || "").trim()).indexOf("Activité");
  const entreprises = {};
  // Date de création de l'entreprise = plus ancienne date de ses contacts, seulement si tous
  // ses contacts en ont une (même règle que handleGetPartnerDetails_)
  const colDateCrea = (dP[0] || []).findIndex(h => String(h || "").trim().toLowerCase() === DATE_CREATION_HEADER.toLowerCase());
  const creaMin = {}, creaIncomplete = {};
  const adrC = _adrColsLecture_(dP[0]), adrLignes = {};   // une seule adresse par entreprise (adresses.gs)
  for (let i = 1; i < dP.length; i++) {
    const idEnt = String(dP[i][1] || "").trim(); if (!idEnt) continue;
    if (!entreprises[idEnt]) entreprises[idEnt] = { id: idEnt, nom: String(dP[i][2] || "").trim(), adresse: "", cp: "", ville: "", contacts: [], alternants: [], anciensAlternants: [] };
    (adrLignes[idEnt] = adrLignes[idEnt] || []).push(_adrDeLigne_(dP[i], adrC));
    const vCrea = colDateCrea >= 0 ? dP[i][colDateCrea] : "";
    const dCrea = _dateCreationToDate_(vCrea);
    if (!dCrea) creaIncomplete[idEnt] = true;
    else if (!creaMin[idEnt] || dCrea < creaMin[idEnt]) creaMin[idEnt] = dCrea;
    if (_cabActivite_ >= 0 && dP[i][_cabActivite_] && !entreprises[idEnt].activite) entreprises[idEnt].activite = String(dP[i][_cabActivite_]);
    if (dP[i][0] || dP[i][3] || dP[i][4] || dP[i][6] || dP[i][5]) entreprises[idEnt].contacts.push({ id_contact: dP[i][0], nom: String(dP[i][3] || "").trim(), prenom: String(dP[i][4] || "").trim(), tel: dP[i][5], email: dP[i][6], tel2: dP[i][9], mail2: dP[i][8], poste: String(dP[i][13] || "").trim(), is_ma: String(dP[i][14] || "Non").trim(), dateCreation: _formatDateCreation_(vCrea) });
  }
  Object.keys(entreprises).forEach(function(idEnt) {
    const a = _adrReference_(adrLignes[idEnt] || []);
    Object.assign(entreprises[idEnt], { adresse: a.adresse, cp: a.cp, ville: a.ville, complement: a.complement, lat: a.lat, lon: a.lon, adrStatut: a.statut, siret: a.siret });
    const d = creaIncomplete[idEnt] ? null : creaMin[idEnt];
    entreprises[idEnt].dateCreation = d ? _formatDateCreation_(d) : "";
    entreprises[idEnt].dateCreationKey = d ? _dateCreationKey_(d) : "";
  });
  // Index insensible à la casse pour matcher les IDs entreprise
  const entUpperIndex = {};
  Object.keys(entreprises).forEach(k => { entUpperIndex[k.toUpperCase()] = k; });
  // Liste des alternants actifs par entreprise (affichage dossier). Le score, lui, n'est
  // plus recalculé à la volée : voir calculerScoreQuotidienEntreprises() plus bas, qui
  // ajoute 1 point/jour par entreprise ayant au moins un étudiant Inscrit/Préinscrit,
  // via un trigger quotidien automatique. On se contente ici de lire le score accumulé.
  for (let j = 1; j < dE.length; j++) {
    const idEntEtu = String(dE[j][11] || "").trim();
    const realKey = entreprises[idEntEtu] ? idEntEtu : (entUpperIndex[idEntEtu.toUpperCase()] || null);
    if (!realKey) continue;
    const statut = String(dE[j][13] || "").toLowerCase();
    const isActiveAlt = statut.includes("altern") || statut.includes("apprenti");
    if (isActiveAlt) {
      entreprises[realKey].alternants.push({ nom: String(dE[j][2] || ""), prenom: String(dE[j][3] || "") });
    }
  }
  const scoreMap = _getScoreEntreprisesMap_(ss);
  Object.values(entreprises).forEach(ent => {
    ent.score = scoreMap[ent.id.toUpperCase()] || 0;
  });
  // Anciens alternants (changements d'entreprise détectés)
  const wsA = ss.getSheetByName("ANCIENS_ALTERNANTS");
  if (wsA && wsA.getLastRow() > 1) {
    const dA = wsA.getDataRange().getValues();
    for (let k = 1; k < dA.length; k++) {
      const idEnt = String(dA[k][1] || "").trim();
      const status = String(dA[k][6] || "").trim();
      if (entreprises[idEnt] && status !== "Erreur") {
        entreprises[idEnt].anciensAlternants.push({ id: String(dA[k][0]), nom: dA[k][3], prenom: dA[k][4], date: dA[k][5], status: status });
      }
    }
  }
  // Dernier échange par entreprise (SUIVI_PARTENARIAT) — comparaison insensible à la casse
  try {
    const allSheets = ss.getSheets();
    const wsSuivi = allSheets.find(s => s.getName().toUpperCase() === "SUIVI_PARTENARIAT") || null;
    if (wsSuivi && wsSuivi.getLastRow() > 1) {
      const dSuivi = wsSuivi.getDataRange().getValues();
      // Index entreprises en majuscules pour matching souple
      const entUpperMap = {};
      Object.keys(entreprises).forEach(k => { entUpperMap[k.toUpperCase()] = k; });
      const lastMap = {};
      for (let s = 1; s < dSuivi.length; s++) {
        const rawId = String(dSuivi[s][0] || "").trim(); if (!rawId) continue;
        const keyUp = rawId.toUpperCase();
        const noteDate = dSuivi[s][2];
        const t = noteDate instanceof Date ? noteDate.getTime() : new Date(noteDate).getTime();
        if (!lastMap[keyUp] || t > lastMap[keyUp].t) {
          lastMap[keyUp] = { t, date: noteDate, auteur: String(dSuivi[s][1] || ""), texte: String(dSuivi[s][3] || "") };
        }
      }
      Object.keys(lastMap).forEach(keyUp => {
        const realKey = entUpperMap[keyUp]; if (!realKey) return;
        const e = lastMap[keyUp];
        const df = e.date instanceof Date ? Utilities.formatDate(e.date, Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm") : String(e.date);
        entreprises[realKey].dateEchange = df;
        entreprises[realKey].contenuEchange = (e.auteur ? e.auteur + " : " : "") + e.texte;
      });
    }
  } catch(eSuivi) {}
  return createJsonResponse_({ success: true, data: Object.values(entreprises) });
  });
}

// ==========================================
// SCORE DES ENTREPRISES (règle nov. 2026)
//  1. Bonus d'office : SCORE_BONUS_ACCUEIL points, une seule fois, dès qu'une entreprise
//     accueille au moins un alternant.
//  2. Chaque jour : SCORE_PTS_JOUR points par alternant présent, multipliés par un coefficient
//     de pondération qui augmente avec le nombre d'alternants :
//        points du jour = n × SCORE_PTS_JOUR × (1 + SCORE_COEF_SUPP × (n − 1))
//     ex. 1 alternant = 5/j · 2 = 12,5/j · 3 = 22,5/j · 5 = 50/j
//  « Alternant » = étudiant Inscrit ou Préinscrit (typologie, col U) dont le statut (col N)
//  est en alternance / apprentissage, rattaché à l'entreprise (col L).
//  Jours manqués (exécution interrompue) rattrapés, 7 jours maximum.
//  Exécution : auditAdressesTick (une fois par jour, après 5 h) + l'ancien déclencheur s'il existe.
// ==========================================
var SCORE_BONUS_ACCUEIL = 100, SCORE_PTS_JOUR = 5, SCORE_COEF_SUPP = 0.25, SCORE_RATTRAPAGE_MAX = 7;
var SCORE_HEADERS = ["ID_Entreprise", "Score", "DernierCalcul", "Bonus accueil le", "Alternants (dernier calcul)", "Points du dernier jour"];

function _getOrCreateScoreEntreprisesSheet_(ss) {
  let s = ss.getSheetByName("SCORE_ENTREPRISES");
  if (!s) {
    s = ss.insertSheet("SCORE_ENTREPRISES");
    s.appendRow(SCORE_HEADERS);
    s.setFrozenRows(1);
  } else if (s.getLastColumn() < SCORE_HEADERS.length) {
    s.getRange(1, 1, 1, SCORE_HEADERS.length).setValues([SCORE_HEADERS]);
  }
  return s;
}

// Lit le score accumulé de chaque entreprise sous forme de map { ID_EN_MAJUSCULES: score }
function _getScoreEntreprisesMap_(ss) {
  const s = _getOrCreateScoreEntreprisesSheet_(ss);
  const data = s.getDataRange().getValues();
  const map = {};
  for (let i = 1; i < data.length; i++) {
    const id = String(data[i][0] || "").trim().toUpperCase();
    if (id) map[id] = Math.round(Number(data[i][1]) || 0);
  }
  return map;
}

function _scorePointsJour_(n) { return n > 0 ? n * SCORE_PTS_JOUR * (1 + SCORE_COEF_SUPP * (n - 1)) : 0; }

/** Calcul quotidien (idempotent : une seule fois par jour et par entreprise via DernierCalcul). */
function calculerScoreQuotidienEntreprises() {
  const ss = SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ");
  const tz = Session.getScriptTimeZone();
  const todayStr = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error("score entreprises : verrou occupé, nouvel essai au prochain passage");
  try {
    const ws = _getOrCreateScoreEntreprisesSheet_(ss);
    const lastRow = ws.getLastRow();
    const rows = lastRow > 1 ? ws.getRange(2, 1, lastRow - 1, SCORE_HEADERS.length).getValues() : [];
    const idx = {};
    rows.forEach(function (r, i) {
      const id = String(r[0] || "").trim().toUpperCase(); if (id) idx[id] = i;
      if (r[2] instanceof Date) r[2] = Utilities.formatDate(r[2], tz, "yyyy-MM-dd");   // anciennes lignes : date convertie par Sheets
      if (r[3] instanceof Date) r[3] = Utilities.formatDate(r[3], tz, "yyyy-MM-dd");
    });

    // alternants par entreprise
    const dE = getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues();
    const nb = {};
    for (let j = 1; j < dE.length; j++) {
      const idEnt = String(dE[j][11] || "").trim().toUpperCase();
      if (!idEnt) continue;
      const typo = String(dE[j][20] || "").toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
      const statut = String(dE[j][13] || "").toLowerCase();
      if (typo.includes("inscrit") && (statut.includes("altern") || statut.includes("apprenti"))) nb[idEnt] = (nb[idEnt] || 0) + 1;
    }

    let maj = 0, bonus = 0, total = 0;
    Object.keys(nb).forEach(function (id) {
      const n = nb[id];
      let i = idx[id];
      if (i === undefined) { rows.push([id, 0, "", "", 0, 0]); i = idx[id] = rows.length - 1; }
      const r = rows[i];
      if (String(r[2] || "") === todayStr && r[5] !== "" && r[5] !== null) return; // déjà compté aujourd'hui (nouvelle règle)
      const ancienneRegleAujourdhui = String(r[2] || "") === todayStr; // +1 de l'ancienne règle déjà donné ce matin
      let score = Number(r[1]) || 0;
      if (!r[3]) { score += SCORE_BONUS_ACCUEIL; r[3] = todayStr; bonus++; }
      // jours écoulés depuis le dernier calcul (rattrapage limité)
      let jours = 1;
      if (ancienneRegleAujourdhui) score -= 1;
      const der = String(r[2] || "") && !ancienneRegleAujourdhui ? new Date(String(r[2]) + "T12:00:00") : null;
      if (der && !isNaN(der)) jours = Math.min(SCORE_RATTRAPAGE_MAX, Math.max(1, Math.round((new Date(todayStr + "T12:00:00") - der) / 86400000)));
      const pts = _scorePointsJour_(n);
      score += pts * jours;
      r[1] = Math.round(score * 10) / 10; r[2] = todayStr; r[4] = n; r[5] = pts;
      maj++; total += pts * jours;
    });
    // entreprises sans alternant aujourd'hui : le score est conservé, plus de points
    rows.forEach(function (r) { const id = String(r[0] || "").trim().toUpperCase(); if (id && !nb[id] && String(r[2] || "") !== todayStr) { r[4] = 0; r[5] = 0; } });
    if (rows.length) {
      // DernierCalcul en texte (évite la conversion automatique en date)
      ws.getRange(2, 3, rows.length, 2).setNumberFormat("@");
      ws.getRange(2, 1, rows.length, SCORE_HEADERS.length).setValues(rows.map(function (r) { return [r[0], r[1], String(r[2] instanceof Date ? Utilities.formatDate(r[2], tz, "yyyy-MM-dd") : (r[2] || "")), String(r[3] instanceof Date ? Utilities.formatDate(r[3], tz, "yyyy-MM-dd") : (r[3] || "")), r[4], r[5]]; }));
    }
    _invalidatePartnersCache_();
    try { logAction_("Système", "", "Calcul", "Entreprises — Score", "-", maj + " entreprise(s) créditée(s), " + bonus + " bonus d'accueil, " + Math.round(total) + " points distribués (" + todayStr + ")"); } catch (eL) {}
    Logger.log("Score entreprises : " + maj + " entreprise(s), " + bonus + " bonus, " + total + " pts — " + todayStr);
  } finally { lock.releaseLock(); }
}

// Appelé par auditAdressesTick (toutes les 5 min) : une seule exécution par jour, après 5 h.
function _scoreEntreprisesAuto_() {
  const tz = Session.getScriptTimeZone(), now = new Date();
  if (Number(Utilities.formatDate(now, tz, "H")) < 5) return;
  const jour = Utilities.formatDate(now, tz, "yyyy-MM-dd"), props = PropertiesService.getScriptProperties();
  if (props.getProperty("SCORE_ENT_JOUR_V2") === jour) return;
  calculerScoreQuotidienEntreprises();
  props.setProperty("SCORE_ENT_JOUR_V2", jour);   // seulement après un calcul réussi
}

/**
 * À exécuter UNE SEULE FOIS depuis l'éditeur Apps Script (▶ Exécuter) pour installer
 * le trigger quotidien du score entreprises.
 */
function creerTriggerScoreEntreprises() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === "calculerScoreQuotidienEntreprises") ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger("calculerScoreQuotidienEntreprises").timeBased().everyDays(1).atHour(5).create();
}

function _getOrCreateAnciensSheet_(ss) {
  let s = ss.getSheetByName("ANCIENS_ALTERNANTS");
  if (!s) {
    s = ss.insertSheet("ANCIENS_ALTERNANTS");
    s.getRange(1, 1, 1, 11).setValues([["ID","ID_Entreprise","ID_Etudiant","Nom","Prenom","Date_Depart","Status","Nom_Entreprise","Classe","Campus","Motif"]]);
    s.setFrozenRows(1);
  }
  return s;
}

// Enregistre un lien historique étudiant ↔ entreprise (évite les doublons actifs)
function _saveAncienLien_(ss, data) {
  var ws = _getOrCreateAnciensSheet_(ss);
  var idEtu = String(data.idEtu||"").trim();
  var idEnt = String(data.idEnt||"").trim().toUpperCase();
  if (!idEtu || !idEnt) return false;
  var existing = ws.getDataRange().getValues();
  var doublon = existing.slice(1).some(function(r){
    return String(r[1]).trim().toUpperCase() === idEnt
        && String(r[2]).trim() === idEtu
        && String(r[6]) !== "Erreur";
  });
  if (doublon) return false;
  ws.appendRow([
    "ANC-" + Date.now(),
    idEnt,
    idEtu,
    String(data.nom||""),
    String(data.prenom||""),
    new Date(),
    "Confirmé",
    String(data.nomEnt||""),
    String(data.classe||""),
    String(data.campus||""),
    String(data.motif||"")
  ]);
  return true;
}

function handleSignalFormerAlternant_(p, ss) {
  try {
    const s = _getOrCreateAnciensSheet_(ss);
    const idEnt = String(p.idEntreprise || "").trim().toUpperCase();
    const idEtu = String(p.idEtudiant || "").trim().toUpperCase();

    // Vérifier doublon
    const existing = s.getDataRange().getValues().slice(1);
    const doublon = existing.some(r => String(r[1]).trim().toUpperCase() === idEnt && String(r[2]).trim() === idEtu && String(r[6]) !== "Erreur");
    if (doublon) return createJsonResponse_({ success: false, message: "Un mouvement est déjà en cours pour cet alternant." });

    // Récupérer classe, campus, nomEnt depuis ETUDIANTS
    const sheetEtu = getSheetSafe_(ss, "ETUDIANTS");
    const dataEtu = sheetEtu.getDataRange().getValues();
    let rowEtu = -1, classe = "", campus = "";
    for (let i = 1; i < dataEtu.length; i++) {
      if (String(dataEtu[i][0]).trim() === idEtu) {
        rowEtu = i + 1;
        classe = String(dataEtu[i][14] || "").trim();
        campus = String(dataEtu[i][22] || "").trim();
        break;
      }
    }

    // Nom de l'entreprise depuis PARTENARIAT
    let nomEnt = "";
    try {
      const dPart = getSheetSafe_(ss, "PARTENARIAT").getDataRange().getValues();
      for (let i = 1; i < dPart.length; i++) {
        if (String(dPart[i][1]).trim().toUpperCase() === idEnt) { nomEnt = String(dPart[i][2] || "").trim(); break; }
      }
    } catch(e2) {}

    // Créer l'entrée ANCIENS_ALTERNANTS (status Confirmé : action intentionnelle depuis dossier entreprise)
    s.appendRow(["ANC-" + Date.now(), idEnt, idEtu, p.nom || "", p.prenom || "", new Date(), "Confirmé", nomEnt, classe, campus, "Départ signalé depuis dossier entreprise"]);

    // Mise à jour bilatérale : retirer l'entreprise du dossier étudiant
    if (rowEtu !== -1) {
      sheetEtu.getRange(rowEtu, 12, 1, 2).setValues([["", ""]]);
      sheetEtu.getRange(rowEtu, 22).setValue("");
      logAction_(p.idAuteur, p.roleAuteur, "Modification", "Dossier étudiant", idEtu, "Entreprise « " + nomEnt + " » retirée automatiquement (départ signalé depuis dossier entreprise)");
    }

    logAction_(p.idAuteur, p.roleAuteur, "Création", "AncienAlternant", idEtu, (p.prenom||"") + " " + (p.nom||"") + " — départ de « " + nomEnt + " » enregistré");
    _invalidatePartnersCache_();
    _invalidatePartnerDetailsCache_(idEnt);
    return createJsonResponse_({ success: true });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleConfirmFormerAlternant_(p, ss) {
  const s = _getOrCreateAnciensSheet_(ss);
  const data = s.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(p.id)) { s.getRange(i + 1, 7).setValue("Confirmé"); _invalidatePartnersCache_(); _invalidatePartnerDetailsCache_(data[i][1]); return createJsonResponse_({ success: true }); }
  }
  return createJsonResponse_({ success: false, message: "Entrée introuvable" });
}

function handleRemoveFormerAlternant_(p, ss) {
  const s = _getOrCreateAnciensSheet_(ss);
  const data = s.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(p.id)) { s.getRange(i + 1, 7).setValue("Erreur"); _invalidatePartnersCache_(); _invalidatePartnerDetailsCache_(data[i][1]); return createJsonResponse_({ success: true }); }
  }
  return createJsonResponse_({ success: false, message: "Entrée introuvable" });
}

// ==========================================
// OFFRES
// ==========================================
function handleGetOffres_(p, ss) {
  // Réponse identique pour tout le monde : mise en cache 20s (endpoint sans cache
  // jusqu'ici, contrairement au dashboard/stats, alors qu'il est aussi très sollicité).
  return getCachedJsonResponse_('offres_v2', 20, function() {
  try {
    const dO = getSheetSafe_(ss, "OFFRES").getDataRange().getValues();
    const dP = getSheetSafe_(ss, "PARTAGES").getDataRange().getValues();
    const dE = getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues();

    // Derniere note tracee par offre (SUIVI_OFFRES)
    const lastNoteMap = {};
    try {
      const dSO = _getSuiviOffresSheet_(ss).getDataRange().getValues();
      for (let s = 1; s < dSO.length; s++) {
        const idO = String(dSO[s][1] || "").trim().toUpperCase();
        if (!idO) continue;
        const d = dSO[s][3];
        const t = d instanceof Date ? d.getTime() : new Date(d).getTime();
        if (!lastNoteMap[idO] || t > lastNoteMap[idO].t) {
          lastNoteMap[idO] = { t, auteur: String(dSO[s][2] || ""), date: d instanceof Date ? Utilities.formatDate(d, Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm") : String(d || ""), texte: String(dSO[s][4] || "") };
        }
      }
    } catch(eSO) {}

    // Dictionnaire ultra-precis : on indexe par ID ET par Email
    const etuMap = {};
    for(let j=1; j<dE.length; j++) {
      let id = String(dE[j][0] || "").trim().toUpperCase();
      let mail = String(dE[j][4] || "").trim().toLowerCase();
      let nomComplet = (dE[j][3] || "") + " " + (dE[j][2] || "");
      if(id) etuMap[id] = nomComplet;
      if(mail) etuMap[mail] = nomComplet;
    }

    // Regroupe les partages par offre en une seule passe (O(N+M) au lieu de O(N×M)
    // avec un .filter() sur tout PARTAGES pour chaque offre) — gain sensible dès que
    // le nombre d'offres et de partages grandit.
    const sharesByOffre = {};
    for (let s = 1; s < dP.length; s++) {
      const idO = String(dP[s][1]).trim();
      if (!idO) continue;
      const key = String(dP[s][0]).trim();
      const nom = etuMap[key.toUpperCase()] || etuMap[key.toLowerCase()] || ("Inconnu (" + key + ")");
      (sharesByOffre[idO] || (sharesByOffre[idO] = [])).push(nom);
    }

    const res = [];
    const _hO = (dO[0] || []).map(h => String(h || "").trim().toLowerCase());
    const _iCpO = _hO.indexOf("lieu — code postal");
    for (let i = 1; i < dO.length; i++) {
      if (dO[i][0]) {
        const idOffre = String(dO[i][0]).trim();
        const sharedWith = sharesByOffre[idOffre] || [];

        const lastNote = lastNoteMap[idOffre.toUpperCase()] || null;
        res.push({
          id: idOffre, url: dO[i][1], date: dO[i][2], plateforme: dO[i][3],
          entreprise: dO[i][4], ville: String(dO[i][5] || "").trim(), cp: _iCpO > -1 ? String(dO[i][_iCpO] || "").trim() : "", missions: dO[i][6],
          qualite: dO[i][9],
          etat: dO[i][13],
          poste: dO[i][14],
          contrat: String(dO[i][15] || ""),
          alt: _classerContratOffre_(idOffre, dO[i][3], dO[i][14], dO[i][15], dO[i][6]),
          destinataires: sharedWith,
          dernierNote: lastNote
        });
      }
    }
    return createJsonResponse_({ success: true, data: res });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
  });
}
// Invalide le cache de handleGetOffres_ après toute écriture sur OFFRES/PARTAGES/SUIVI_OFFRES
function _invalidateOffresCache_() {
  try { CacheService.getScriptCache().remove('offres_v2'); } catch(e) {}
}

function handleAddOffre_(p, ss) {
  getSheetSafe_(ss, "OFFRES").appendRow([
    "OFR" + new Date().getTime().toString() + Math.floor(100 + Math.random() * 900), // A : ID (timestamp complet + suffixe aléatoire pour éviter toute collision)
    p.url,              // B : Lien
    new Date(),         // C : Date
    p.plateforme,       // D : Plateforme
    p.entreprise,       // E : Entreprise
    p.ville || "",      // F : Ville
    p.missions,         // G : Missions
    "",                 // H
    "",                 // I
    p.qualite || "À qualifier", // J : Qualité_offre (Index 9)
    "",                 // K
    "",                 // L
    "",                 // M
    "Non partagée",              // N : Etat_offre (Index 13) — géré automatiquement par handlePartagerOffre_
    p.poste             // O : Poste
  ]); 

  logAction_(p.idAuteur, p.roleAuteur, "Création", "Offres", "Nouvelle Offre", "A ajouté l'offre : " + p.poste + " chez " + p.entreprise + " (" + (p.plateforme || "?") + ") — " + (p.ville || "Ville ?") + " — Statut: À qualifier");
  _invalidateOffresCache_();
  return createJsonResponse_({ success: true });
}



// --- MISE À JOUR D'UNE OFFRE EXISTANTE ---
function handleUpdateOffre_(p, ss) {
  try {
    const sheet = getSheetSafe_(ss, "OFFRES");
    const data = sheet.getDataRange().getValues();

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(p.id)) {
        const oldRow = data[i];

        // Construire le détail du log avec comparaison avant/après
        const changes = [];
        if ((oldRow[9] || "À qualifier") !== (p.qualite || "")) changes.push("Statut: " + (oldRow[9] || "À qualifier") + " → " + p.qualite);
        if ((oldRow[13] || "Non partagée") !== (p.etat || "") && p.etat) changes.push("État: " + (oldRow[13] || "Non partagée") + " → " + p.etat);
        if ((oldRow[14] || "") !== (p.poste || "")) changes.push("Poste: " + (oldRow[14] || "-") + " → " + p.poste);
        if ((oldRow[4] || "") !== (p.entreprise || "")) changes.push("Entreprise: " + (oldRow[4] || "-") + " → " + p.entreprise);
        if ((oldRow[5] || "") !== (p.ville || "")) changes.push("Ville: " + (oldRow[5] || "-") + " → " + p.ville);

        // Tracer la modification des notes internes dans SUIVI_OFFRES
        const oldMissions = String(oldRow[6] || "").trim();
        const newMissions = String(p.missions || "").trim();
        if (newMissions && newMissions !== oldMissions) {
          try {
            const wsNote = _getSuiviOffresSheet_(ss);
            wsNote.appendRow(["ON-" + Date.now(), String(p.id).trim(), p.idAuteur || "Inconnu", new Date(), "📝 Notes internes : " + newMissions]);
          } catch(eN) {}
          changes.push("Notes internes modifiées");
        }

        // 1. Mise à jour des informations classiques — un seul appel setValues() groupé
        // au lieu de 8 appels setValue() séparés (cause probable des mises à jour de
        // statut lentes/perdues sous charge : "vérifiée", "partagée", etc.)
        const rowCopy = oldRow.slice();
        rowCopy[1] = p.url;
        rowCopy[3] = p.plateforme;
        rowCopy[4] = p.entreprise;
        rowCopy[5] = p.ville || "";
        rowCopy[6] = p.missions;
        rowCopy[14] = p.poste;
        rowCopy[9] = p.qualite;
        if (p.etat) rowCopy[13] = p.etat;
        // Offre déjà partagée : jamais « Non partagée », et qualité au moins « Vérifiée » (sauf Obsolète)
        try {
          const dejaPartagee = getSheetSafe_(ss, "PARTAGES").getDataRange().getValues().some(r => String(r[1]).trim() === String(p.id).trim());
          if (dejaPartagee) {
            if (String(rowCopy[13] || "").indexOf("Partagée") === -1) rowCopy[13] = "Partagée";
            if (String(rowCopy[9] || "").trim() !== "Obsolète") rowCopy[9] = "Vérifiée";
          }
        } catch (eP) {}
        sheet.getRange(i + 1, 1, 1, rowCopy.length).setValues([rowCopy]);

        const logDetail = changes.length > 0
          ? "Offre " + (oldRow[14] || p.poste) + " | " + changes.join(" | ")
          : "Mise à jour offre " + (p.poste || p.id);
        logAction_(p.idAuteur, p.roleAuteur, "Modification", "Offres", p.id, logDetail);
        _invalidateOffresCache_();
        // Invalide aussi le cache des dossiers des étudiants à qui cette offre a été partagée,
        // sinon le lien/l'état affichés côté dossier peuvent rester périmés jusqu'à 20s.
        try {
          const dataPartages = getSheetSafe_(ss, "PARTAGES").getDataRange().getValues();
          dataPartages.forEach(r => {
            if (String(r[1]).trim() === String(p.id).trim()) _invalidateStudentDetailsCache_(r[0]);
          });
        } catch(eCache) {}
        return createJsonResponse_({ success: true, message: "Offre mise à jour !" });
      }
    }
    return createJsonResponse_({ success: false, message: "Offre introuvable dans le tableur." });
  } catch (e) {
    return createJsonResponse_({ success: false, message: e.toString() });
  }
}

// --- CHANGEMENT GROUPÉ DE QUALITÉ / ÉTAT SUR PLUSIEURS OFFRES ---
// Ne touche QUE les colonnes Qualité (J) et/ou État (N) des offres sélectionnées,
// sans réécrire les autres champs (contrairement à handleUpdateOffre_ qui suppose une
// fiche complète) — pense à sélection multiple + action groupée côté offres.html.
function handleBulkUpdateOffres_(p, ss) {
  try {
    const ids = Array.isArray(p.ids) ? p.ids.map(id => String(id).trim()).filter(Boolean) : [];
    if (!ids.length) return createJsonResponse_({ success: false, message: "Aucune offre sélectionnée." });
    if (!p.qualite && !p.etat) return createJsonResponse_({ success: false, message: "Aucun changement demandé." });

    const sheet = getSheetSafe_(ss, "OFFRES");
    const data = sheet.getDataRange().getValues();
    const idSet = new Set(ids);
    const libelles = [];
    let count = 0;

    for (let i = 1; i < data.length; i++) {
      const rowId = String(data[i][0]).trim();
      if (!idSet.has(rowId)) continue;
      if (p.qualite) sheet.getRange(i + 1, 10).setValue(p.qualite); // Colonne J : Qualité
      if (p.etat)    sheet.getRange(i + 1, 14).setValue(p.etat);    // Colonne N : État
      libelles.push(String(data[i][14] || rowId) + " chez " + String(data[i][4] || "?"));
      count++;
    }

    if (count === 0) return createJsonResponse_({ success: false, message: "Aucune des offres sélectionnées n'a été trouvée." });

    const changement = [p.qualite ? "Qualité → " + p.qualite : null, p.etat ? "État → " + p.etat : null].filter(Boolean).join(", ");
    logAction_(p.idAuteur, p.roleAuteur, "Modification", "Offres", count + " offre(s)",
      "Changement groupé (" + changement + ") sur " + count + " offre(s) : " + libelles.slice(0, 15).join(" ; ") + (libelles.length > 15 ? "…" : ""));

    _invalidateOffresCache_();
    return createJsonResponse_({ success: true, count: count });
  } catch (e) {
    return createJsonResponse_({ success: false, message: e.toString() });
  }
}
// ==========================================
// COMMUNICATION & CAMPAGNES
// ==========================================
// Invalide le cache de handleGetCampagnes_ après toute écriture sur CAMPAGNES.
function _invalidateCampagnesCache_() {
  try { CacheService.getScriptCache().remove('campagnes_v1'); } catch(e) {}
}

// Schéma de l'onglet CAMPAGNES (aligné sur les libellés d'en-tête) :
// A(0) ID | B(1) Nom | C(2) Objet | D(3) Corps/message | E(4) Cible | F(5) Fréquence
//  | G(6) DernierEnvoi | H(7) Statut | I(8) PJ_URL | J(9) EmailsManuels | K(10) EmailsExclus
var CAMP_COL = { ID:0, NOM:1, OBJET:2, CORPS:3, CIBLE:4, FREQ:5, DERNIER:6, STATUT:7, PJ:8, MANUELS:9, EXCLUS:10, FILTRES:11 }; // L(11) Filtres avancés JSON (campagnes_filtres.gs)

function handleGetCampagnes_(ss) {
  // Mise en cache 20s : évite de relire toute la feuille CAMPAGNES à chaque ouverture.
  return getCachedJsonResponse_('campagnes_v1', 20, function() {
  try {
    const sheet = getSheetSafe_(ss, "CAMPAGNES");
    const data = sheet.getDataRange().getValues();
    const campaigns = [];
    for (let i = 1; i < data.length; i++) {
      if (!data[i][CAMP_COL.ID]) continue;
      campaigns.push({
        id: data[i][CAMP_COL.ID], nom: data[i][CAMP_COL.NOM],
        objet: data[i][CAMP_COL.OBJET], message: data[i][CAMP_COL.CORPS],
        cibles: data[i][CAMP_COL.CIBLE], frequence: data[i][CAMP_COL.FREQ],
        dernierEnvoi: data[i][CAMP_COL.DERNIER], statut: data[i][CAMP_COL.STATUT],
        pjUrl: data[i][CAMP_COL.PJ] || "",
        emailsManuels: data[i][CAMP_COL.MANUELS] || "", emailsExclus: data[i][CAMP_COL.EXCLUS] || "",
        filtres: _campNormFiltres_(data[i][CAMP_COL.FILTRES]), filtresResume: _campFiltresResume_(data[i][CAMP_COL.FILTRES])
      });
    }
    return createJsonResponse_({ success: true, data: campaigns });
  } catch (e) { return createJsonResponse_({ success: false, message: e.toString() }); }
  });
}

/**
 * À exécuter UNE SEULE FOIS depuis l'éditeur Apps Script.
 * Écrit l'en-tête correct de l'onglet CAMPAGNES (les anciens libellés ne
 * correspondaient plus à ce que le code écrit réellement).
 */
function setupCampagnesSheet() {
  var ss = SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ");
  var ws = ss.getSheetByName("CAMPAGNES") || ss.insertSheet("CAMPAGNES");
  ws.getRange(1, 1, 1, 11).setValues([[
    "ID", "Nom", "Objet", "Corps (message HTML)", "Cible", "Fréquence",
    "DernierEnvoi", "Statut", "PJ_URL", "EmailsManuels", "EmailsExclus"
  ]]);
  ws.setFrozenRows(1);
  ws.getRange(1, 1, 1, 11).setFontWeight("bold").setBackground("#1A4E8A").setFontColor("#ffffff");
  Logger.log("En-tête CAMPAGNES mis à jour.");
}

function handleGetSettings_(ss) {
  if (!ss) ss = SpreadsheetApp.getActiveSpreadsheet();
  const data = getSheetSafe_(ss, "CONFIG").getDataRange().getValues();
  let emailTest = "mokhtarimehdi.pro@gmail.com";
  for(let i=1; i<data.length; i++) if(String(data[i][0]).trim() === "email_test") emailTest = data[i][1]; 
  return createJsonResponse_({ success: true, email_test: emailTest });
}

function handleSaveSettings_(p, ss) {
  const ws = getSheetSafe_(ss, "CONFIG"); const data = ws.getDataRange().getValues();
  for(let i=1; i<data.length; i++) if(String(data[i][0]).trim() === "email_test") { ws.getRange(i+1, 2).setValue(p.email_test); return createJsonResponse_({ success: true }); }
  ws.appendRow(["email_test", p.email_test]); return createJsonResponse_({ success: true });
}

function handleSaveCampaign_(p, ss) {
  const ws = getSheetSafe_(ss, "CAMPAGNES");
  const isNew = !p.id;
  const id = isNew ? "CMP" + new Date().getTime() : p.id;
  
  // On s'assure que la cible est bien une chaîne de caractères
  const cibleStr = typeof p.cible === 'object' ? JSON.stringify(p.cible) : p.cible;

  // Structure des colonnes (14 au total) :
  // A:ID, B:Nom, C:Objet, D:Corps/Accroche, E:Cible, F:Type, G:DernierEnvoi, 
  // H:Statut, I:PJ_URL, J:Flyer_URL, K:LienExt, L:Campus, M:DateEvt, N:Horaires
  
  const rowData = [
    id, p.nom, p.objet, "", cibleStr, p.type, 
    p.dernierEnvoi || "", p.statut || "Brouillon", p.pjUrl || "", p.flyerUrl || "", 
    p.lienExterne || "", p.campus, p.dateEvt, p.horaires, p.emailsLibres || "", 
    p.accroche || "" // <-- ACCROCHE BIEN PLACÉE EN 16ÈME POSITION (COLONNE P)
  ];

  if (isNew) {
    ws.appendRow(rowData);
  } else {
    const data = ws.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === id) {
        // On met à jour de la colonne B (index 2) à N (index 14) -> soit 13 colonnes
        // On ne touche pas à l'ID (colonne A)
        const updateData = rowData.slice(1); 
        ws.getRange(i + 1, 2, 1, updateData.length).setValues([updateData]);
        break;
      }
    }
  }
  return createJsonResponse_({ success: true, message: "Campagne sauvegardée avec succès." });
}

function handleDeleteCampaign_(p, ss) {
  try {
    const sheet = getSheetSafe_(ss, "CAMPAGNES");
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][CAMP_COL.ID]) === String(p.id || p.campaignId)) {
        sheet.getRange(i + 1, CAMP_COL.STATUT + 1).setValue("Archivé");
        break;
      }
    }
    _invalidateCampagnesCache_();
    return createJsonResponse_({ success: true, message: "Campagne rangée dans l'historique." });
  } catch (e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

/**
 * MOTEUR D'ENVOI HECG - ZERO EMOJI & LIEN INSCRIPTION PROSPECTS
 */
/**
 * ÉTAPE 2 : MOTEUR D'ENVOI INTELLIGENT HECG
 */
function handleSendComMail_(p, ss) {
  const isTest = p.isTest;
  const cmpId = p.id;
  const type = p.type;
  const subject = p.objet;
  
  // ON PREND DIRECTEMENT LA LISTE VALIDÉE PAR L'UTILISATEUR
  let emailsArray = [];
  if (isTest) {
    emailsArray.push(p.testEmail);
  } else {
    emailsArray = p.finalEmails || [];
  }

  if (emailsArray.length === 0) return createJsonResponse_({ success: false, message: "Aucun destinataire validé pour l'envoi." });



  // 2. PRÉPARATION DU CONTENU HTML (SANS EMOJI)
  const addrMarseille = "39 Rue Sainte Cecile, 13005 Marseille";
  const addrAix = "Le Mansard B, 2 Pl. Romee de Villeneuve, 13090 Aix-en-Provence";
  const campusAddr = (p.campus === "Aix") ? addrAix : addrMarseille;
  const regURL = p.lienExterne || (ScriptApp.getService().getUrl() + "?page=inscription&id=" + cmpId);
  
  let htmlBody = "";
  if (type === "Atelier CV") {
    htmlBody = getTemplateCV().replace(/{{INSERER_ICI_ADRESSE_CAMPUS}}/g, campusAddr).replace(/{{VOTRE_LIEN_D_INSCRIPTION_ICI}}/g, regURL);
  } else if (type === "Atelier LinkedIn") {
    htmlBody = getTemplateLinkedIn().replace(/{{INSERER_ICI_ADRESSE_CAMPUS}}/g, campusAddr).replace(/{{VOTRE_LIEN_D_INSCRIPTION_ICI}}/g, regURL);
  } else if (type === "Atelier Mixte") {
    htmlBody = getTemplateMixte().replace(/{{INSERER_ICI_ADRESSE_CAMPUS}}/g, campusAddr).replace(/{{VOTRE_LIEN_D_INSCRIPTION_ICI}}/g, regURL);
  } else if (type === "JPO") {
    const infoJPO = (p.dateEvt ? new Date(p.dateEvt).toLocaleDateString('fr-FR') : "") + " | " + (p.horaires || "") + " | Campus " + (p.campus || "Marseille");
    htmlBody = getTemplateJPO().replace(/{{INSERER_DATE_ICI}}/g, infoJPO).replace(/{{INSERER_HORAIRES_ICI}}/g, p.horaires || "").replace(/{{INSERER_CAMPUS_ET_ADRESSE_ICI}}/g, campusAddr).replace(/{{LIEN_INSCRIPTION_JPO_ICI}}/g, regURL);
  } else {
    // --- LOGIQUE POUR LE TEMPLATE SALON ---
    htmlBody = getTemplateSalon();

    // 1. Texte de secours (si le champ accroche est vide dans l'interface)
    const texteSecours = "Choisir sa formation, c'est avant tout une rencontre humaine. Nos équipes se déplacent pour échanger avec vous, comprendre vos ambitions et dessiner ensemble votre futur parcours en alternance.";

    // 2. On choisit le texte (Accroche ou Secours)
    let texteFinal = (p.accroche && p.accroche.trim() !== "") 
                     ? p.accroche.replace(/\n/g, '<br>') 
                     : texteSecours;

    // 3. On fait les remplacements
    htmlBody = htmlBody
      .replace(/{{TEXTE_ACCROCHE}}/g, texteFinal)
      .replace(/{{NOM_DU_SALON_OU_EVENEMENT}}/g, p.nom || "")
      .replace(/{{DATE_ET_HORAIRES}}/g, p.dateEvt ? new Date(p.dateEvt).toLocaleDateString('fr-FR') : "")
      .replace(/{{LIEU_ET_ADRESSE}}/g, p.lieuLibre || campusAddr)
      .replace(/{{LIEN_INSCRIPTION_ICI}}/g, regURL);
  }

  // Insertion du Flyer si présent
  if (p.flyerUrl) {
    htmlBody = `<div style="text-align:center; margin-bottom:20px;"><img src="${p.flyerUrl}" style="max-width:100%; border-radius:10px;"></div>` + htmlBody;
  }

  // 3. ENVOI PAR PAQUETS (ANTI-SPAM)
  const options = { bcc: "", htmlBody: htmlBody + getSignatureHTML(), name: "HECG - Ecole de Gestion", body: "Merci de consulter ce mail en mode HTML pour voir l'invitation HECG." };
  if (p.pjUrl) { try { let fid = p.pjUrl.match(/id=([^&]+)/) || p.pjUrl.match(/d\/([^/]+)/); if(fid) options.attachments = [DriveApp.getFileById(fid[1]).getBlob()]; } catch(e){} }

  const chunkSize = 50;
  let sentCount = 0;
  let sentEmails = [];
  const errorsList = [];

  for (let i = 0; i < emailsArray.length; i += chunkSize) {
    const chunk = emailsArray.slice(i, i + chunkSize);
    try {
      options.bcc = chunk.join(',');
      GmailApp.sendEmail(Session.getActiveUser().getEmail(), subject, "", options);
      sentCount += chunk.length;
      sentEmails = sentEmails.concat(chunk);
    } catch(eChunk) {
      errorsList.push("Lot " + (Math.floor(i/chunkSize)+1) + " (" + chunk.length + " dest.) : " + eChunk.toString());
    }
  }

  if (sentCount === 0 && errorsList.length > 0) {
    return createJsonResponse_({ success: false, message: "Envoi totalement échoué.\n" + errorsList.join("\n") });
  }

  // Mise à jour statut dès qu'au moins un mail est parti (ou si test réussi)
  if (!isTest) {
    try {
      const ws = getSheetSafe_(ss, "CAMPAGNES_COM");
      const d = ws.getDataRange().getValues();
      for(let i = 1; i < d.length; i++) {
        if(String(d[i][0]) === cmpId) {
          ws.getRange(i+1, 7).setValue(new Date());
          ws.getRange(i+1, 8).setValue("Diffusé");
          break;
        }
      }
      _invalidateComEventsCache_();
    } catch(eStatus) {}
  }

  const modeDiffusion = isTest ? "Test" : "Envoi réel";
  const logDetail = modeDiffusion + " — " + (p.nom || p.type || "Campagne") + " | Objet: « " + (p.objet || subject || "?") + " » | " + sentCount + "/" + emailsArray.length + " envoyé(s)" + (errorsList.length > 0 ? " | " + errorsList.length + " lot(s) en erreur" : "");
  logAction_(p.idAuteur, p.roleAuteur, "Action", "Campagne", cmpId, logDetail);
  logMailDetail_(ss, {
    auteur: p.idAuteur || "Système",
    categorie: "Com & Événement",
    sousCat: (isTest ? "[TEST] " : "") + (p.type || "Campagne"),
    objet: subject,
    destinataires: sentEmails,
    corps: htmlBody,
    sourceId: cmpId
  });

  const partialSuccess = errorsList.length > 0 && sentCount > 0;
  const msgBase = isTest ? "Mail de test envoyé !" : (partialSuccess ? "Envoi partiel : " + sentCount + "/" + emailsArray.length + " contacts atteints." : "Campagne diffusée avec succès à " + sentCount + " contacts.");
  return createJsonResponse_({
    success: true,
    partialSuccess: partialSuccess,
    sent: sentCount,
    failed: emailsArray.length - sentCount,
    errors: errorsList,
    message: msgBase
  });
}

// --- TRAMES NETTOYÉES SANS EMOJI ---
function getTemplateCV() {
  return `<!DOCTYPE html>
<html lang="fr">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Atelier CV HECG</title>
</head>
<body style="margin: 0; padding: 0; font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; background-color: #f4f7f9; color: #333;">

    <table align="center" border="0" cellpadding="0" cellspacing="0" width="100%" style="max-width: 600px; background-color: #ffffff; margin-top: 20px; border-radius: 8px; overflow: hidden; box-shadow: 0 4px 10px rgba(0,0,0,0.05);">
        
        <!-- HEADER AVEC LOGO (LIEN VERS SITE WEB) -->
        <tr>
            <td align="center" style="padding: 30px 20px;">
                <a href="https://hecg.fr/" target="_blank">
                    <img src="https://hecg.fr/wp-content/uploads/2025/03/LOGO-FORMAT-PNG-1-1.png" alt="Logo HECG" width="180" style="display: block; border: 0;">
                </a>
            </td>
        </tr>

        <!-- HERO SECTION AVEC DÉGRADÉ -->
        <tr>
            <td style="background: linear-gradient(135deg, #004a99 0%, #002a5c 100%); padding: 40px 30px; text-align: center;">
                <h1 style="color: #ffffff; margin: 0; font-size: 26px; font-weight: 700; letter-spacing: -0.5px;">Transformez votre CV en aimant à recruteurs 🚀</h1>
                <p style="color: #d1e3ff; font-size: 16px; margin-top: 15px;">Participez à nos ateliers exclusifs pour décrocher votre prochaine alternance.</p>
            </td>
        </tr>

        <!-- CORPS DU MAIL -->
        <tr>
            <td style="padding: 20px 30px 40px 30px;">
                
                <!-- LISTE À PUCES STYLISÉE -->
                <table width="100%" cellpadding="0" cellspacing="0" style="margin: 10px 0;">
                    <tr>
                        <td style="padding: 10px 0;">
                            <span style="background-color: #ff8c00; color: white; padding: 2px 8px; border-radius: 4px; font-weight: bold; margin-right: 10px;">✔</span> 
                            <span style="font-size: 15px;">Mise en page pro et moderne aux couleurs de l'établissement</span>
                        </td>
                    </tr>
                    <tr>
                        <td style="padding: 10px 0;">
                            <span style="background-color: #ff8c00; color: white; padding: 2px 8px; border-radius: 4px; font-weight: bold; margin-right: 10px;">✔</span> 
                            <span style="font-size: 15px;">Mots-clés stratégiques pour les recruteurs</span>
                        </td>
                    </tr>
                    <tr>
                        <td style="padding: 10px 0;">
                            <span style="background-color: #ff8c00; color: white; padding: 2px 8px; border-radius: 4px; font-weight: bold; margin-right: 10px;">✔</span> 
                            <span style="font-size: 15px;">Feedback personnalisé en direct</span>
                        </td>
                    </tr>
                </table>

                <!-- INFO LIEU DYNAMIQUE -->
                <div style="background-color: #f8f9fa; border-left: 4px solid #004a99; padding: 20px; margin-top: 30px;">
                    <p style="margin: 0; font-weight: bold; color: #004a99;">📍 Lieu de l'atelier :</p>
                    <p style="margin: 5px 0 0 0; font-size: 15px; color: #555;">
                        <!-- REMPLACER ICI PAR L'ADRESSE : 
                             Marseille : 39 Rue Sainte Cécile, 13005 Marseille 
                             Aix : Le Mansard B, 2 Pl. Romée de Villeneuve, 13090 Aix-en-Provence 
                        -->
                        <strong>{{INSERER_ICI_ADRESSE_CAMPUS}}</strong>
                    </p>
                </div>

                <!-- CALL TO ACTION -->
                <table width="100%" cellpadding="0" cellspacing="0" style="margin-top: 40px;">
                    <tr>
                        <td align="center">
                            <!-- === ATTENTION : INSERER VOTRE LIEN D'INSCRIPTION CI-DESSOUS === -->
                            <a href="{{VOTRE_LIEN_D_INSCRIPTION_ICI}}" style="background-color: #ff8c00; color: #ffffff; padding: 18px 35px; text-decoration: none; font-size: 18px; font-weight: bold; border-radius: 50px; display: inline-block;">
                                M'inscrire à l'atelier
                            </a>
                        </td>
                    </tr>
                </table>
            </td>
        </tr>

        <!-- FOOTER & RÉSEAUX SOCIAUX -->
        <tr>
            <td style="background-color: #001a38; color: #ffffff; padding: 40px 30px; text-align: center;">
                <p style="font-size: 14px; margin-bottom: 20px; opacity: 0.8;">Suivez les actualités de l'HECG :</p>
                
                <table align="center" cellpadding="0" cellspacing="0">
                    <tr>
                        <!-- LINKEDIN -->
                        <td style="padding: 0 15px;">
                            <a href="https://linkedin.com/in/hecg-aix-marseille-a21232239" target="_blank">
                                <img src="https://cdn-icons-png.flaticon.com/512/174/174857.png" alt="LinkedIn" width="30" style="display: block; filter: brightness(0) invert(1);">
                            </a>
                        </td>
                        <!-- INSTAGRAM -->
                        <td style="padding: 0 15px;">
                            <a href="https://www.instagram.com/hecgecole" target="_blank">
                                <img src="https://cdn-icons-png.flaticon.com/512/174/174855.png" alt="Instagram" width="30" style="display: block; filter: brightness(0) invert(1);">
                            </a>
                        </td>
                        <!-- TIKTOK -->
                        <td style="padding: 0 15px;">
                            <a href="https://www.tiktok.com/@hecgmarseille" target="_blank">
                                <img src="https://cdn-icons-png.flaticon.com/512/3046/3046121.png" alt="TikTok" width="30" style="display: block; filter: brightness(0) invert(1);">
                            </a>
                        </td>
                    </tr>
                </table>

                <div style="margin-top: 30px; padding-top: 20px; border-top: 1px solid rgba(255,255,255,0.1); font-size: 12px; opacity: 0.6;">
                    <p>© 2026 HECG - Hautes Etudes de Comptabilité et de Gestion<br>
                    <a href="https://hecg.fr/" style="color: #ffffff; text-decoration: underline;">www.hecg.fr</a></p>
                </div>
            </td>
        </tr>
    </table>

</body>
</html>`;
}
function getTemplateLinkedIn() {
  return `<!DOCTYPE html>
<html lang="fr">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Atelier LinkedIn HECG</title>
</head>
<body style="margin: 0; padding: 0; font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; background-color: #f4f7f9; color: #333;">

    <table align="center" border="0" cellpadding="0" cellspacing="0" width="100%" style="max-width: 600px; background-color: #ffffff; margin-top: 20px; border-radius: 8px; overflow: hidden; box-shadow: 0 4px 10px rgba(0,0,0,0.05);">
        
        <!-- HEADER AVEC LOGO (LIEN VERS SITE WEB) -->
        <tr>
            <td align="center" style="padding: 30px 20px;">
                <a href="https://hecg.fr/" target="_blank">
                    <img src="https://hecg.fr/wp-content/uploads/2025/03/LOGO-FORMAT-PNG-1-1.png" alt="Logo HECG" width="180" style="display: block; border: 0;">
                </a>
            </td>
        </tr>

        <!-- HERO SECTION AVEC DÉGRADÉ -->
        <tr>
            <td style="background: linear-gradient(135deg, #004a99 0%, #002a5c 100%); padding: 40px 30px; text-align: center;">
                <h1 style="color: #ffffff; margin: 0; font-size: 26px; font-weight: 700; letter-spacing: -0.5px;">Devenez incontournable sur LinkedIn 🚀</h1>
                <p style="color: #d1e3ff; font-size: 16px; margin-top: 15px;">Participez à nos ateliers exclusifs pour décrocher votre prochaine alternance.</p>
            </td>
        </tr>

        <!-- CORPS DU MAIL -->
        <tr>
            <td style="padding: 20px 30px 40px 30px;">
                
                <!-- LISTE À PUCES STYLISÉE -->
                <table width="100%" cellpadding="0" cellspacing="0" style="margin: 10px 0;">
                    <tr>
                        <td style="padding: 10px 0;">
                            <span style="background-color: #ff8c00; color: white; padding: 2px 8px; border-radius: 4px; font-weight: bold; margin-right: 10px;">✔</span> 
                            <span style="font-size: 15px;">Profil pro et moderne aux couleurs de l'établissement</span>
                        </td>
                    </tr>
                    <tr>
                        <td style="padding: 10px 0;">
                            <span style="background-color: #ff8c00; color: white; padding: 2px 8px; border-radius: 4px; font-weight: bold; margin-right: 10px;">✔</span> 
                            <span style="font-size: 15px;">Maîtrise des outils de réseautage stratégique</span>
                        </td>
                    </tr>
                    <tr>
                        <td style="padding: 10px 0;">
                            <span style="background-color: #ff8c00; color: white; padding: 2px 8px; border-radius: 4px; font-weight: bold; margin-right: 10px;">✔</span> 
                            <span style="font-size: 15px;">Feedback personnalisé sur votre profil en direct</span>
                        </td>
                    </tr>
                </table>

                <!-- INFO LIEU DYNAMIQUE -->
                <div style="background-color: #f8f9fa; border-left: 4px solid #004a99; padding: 20px; margin-top: 30px;">
                    <p style="margin: 0; font-weight: bold; color: #004a99;">📍 Lieu de l'atelier :</p>
                    <p style="margin: 5px 0 0 0; font-size: 15px; color: #555;">
                        <!-- REMPLACER ICI PAR L'ADRESSE : 
                             Marseille : 39 Rue Sainte Cécile, 13005 Marseille 
                             Aix : Le Mansard B, 2 Pl. Romée de Villeneuve, 13090 Aix-en-Provence 
                        -->
                        <strong>{{INSERER_ICI_ADRESSE_CAMPUS}}</strong>
                    </p>
                </div>

                <!-- CALL TO ACTION -->
                <table width="100%" cellpadding="0" cellspacing="0" style="margin-top: 40px;">
                    <tr>
                        <td align="center">
                            <!-- === ATTENTION : INSERER VOTRE LIEN D'INSCRIPTION CI-DESSOUS === -->
                            <a href="{{VOTRE_LIEN_D_INSCRIPTION_ICI}}" style="background-color: #ff8c00; color: #ffffff; padding: 18px 35px; text-decoration: none; font-size: 18px; font-weight: bold; border-radius: 50px; display: inline-block;">
                                M'inscrire à l'atelier
                            </a>
                        </td>
                    </tr>
                </table>
            </td>
        </tr>

        <!-- FOOTER & RÉSEAUX SOCIAUX -->
        <tr>
            <td style="background-color: #001a38; color: #ffffff; padding: 40px 30px; text-align: center;">
                <p style="font-size: 14px; margin-bottom: 20px; opacity: 0.8;">Suivez les actualités de l'HECG :</p>
                
                <table align="center" cellpadding="0" cellspacing="0">
                    <tr>
                        <!-- LINKEDIN -->
                        <td style="padding: 0 15px;">
                            <a href="https://linkedin.com/in/hecg-aix-marseille-a21232239" target="_blank">
                                <img src="https://cdn-icons-png.flaticon.com/512/174/174857.png" alt="LinkedIn" width="30" style="display: block; filter: brightness(0) invert(1);">
                            </a>
                        </td>
                        <!-- INSTAGRAM -->
                        <td style="padding: 0 15px;">
                            <a href="https://www.instagram.com/hecgecole" target="_blank">
                                <img src="https://cdn-icons-png.flaticon.com/512/174/174855.png" alt="Instagram" width="30" style="display: block; filter: brightness(0) invert(1);">
                            </a>
                        </td>
                        <!-- TIKTOK -->
                        <td style="padding: 0 15px;">
                            <a href="https://www.tiktok.com/@hecgmarseille" target="_blank">
                                <img src="https://cdn-icons-png.flaticon.com/512/3046/3046121.png" alt="TikTok" width="30" style="display: block; filter: brightness(0) invert(1);">
                            </a>
                        </td>
                    </tr>
                </table>

                <div style="margin-top: 30px; padding-top: 20px; border-top: 1px solid rgba(255,255,255,0.1); font-size: 12px; opacity: 0.6;">
                    <p>© 2026 HECG - Hautes Etudes de Comptabilité et de Gestion<br>
                    <a href="https://hecg.fr/" style="color: #ffffff; text-decoration: underline;">www.hecg.fr</a></p>
                </div>
            </td>
        </tr>
    </table>

</body>
</html>`;
}
function getTemplateMixte() {
  return `<!DOCTYPE html>
<html lang="fr">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Atelier CV & LinkedIn HECG</title>
</head>
<body style="margin: 0; padding: 0; font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; background-color: #f4f7f9; color: #333;">

    <table align="center" border="0" cellpadding="0" cellspacing="0" width="100%" style="max-width: 600px; background-color: #ffffff; margin-top: 20px; border-radius: 8px; overflow: hidden; box-shadow: 0 4px 10px rgba(0,0,0,0.05);">
        
        <!-- HEADER AVEC LOGO (LIEN VERS SITE WEB) -->
        <tr>
            <td align="center" style="padding: 30px 20px;">
                <a href="https://hecg.fr/" target="_blank">
                    <img src="https://hecg.fr/wp-content/uploads/2025/03/LOGO-FORMAT-PNG-1-1.png" alt="Logo HECG" width="180" style="display: block; border: 0;">
                </a>
            </td>
        </tr>

        <!-- HERO SECTION AVEC DÉGRADÉ -->
        <tr>
            <td style="background: linear-gradient(135deg, #004a99 0%, #002a5c 100%); padding: 40px 30px; text-align: center;">
                <h1 style="color: #ffffff; margin: 0; font-size: 26px; font-weight: 700; letter-spacing: -0.5px;">Boostez votre visibilité : CV & LinkedIn 🚀</h1>
                <p style="color: #d1e3ff; font-size: 16px; margin-top: 15px;">Un atelier combiné exclusif pour décrocher votre prochaine alternance.</p>
            </td>
        </tr>

        <!-- CORPS DU MAIL -->
        <tr>
            <td style="padding: 20px 30px 40px 30px;">
                
                <!-- LISTE À PUCES STYLISÉE -->
                <table width="100%" cellpadding="0" cellspacing="0" style="margin: 10px 0;">
                    <tr>
                        <td style="padding: 10px 0;">
                            <span style="background-color: #ff8c00; color: white; padding: 2px 8px; border-radius: 4px; font-weight: bold; margin-right: 10px;">✔</span> 
                            <span style="font-size: 15px;">CV pro aux couleurs de l'établissement</span>
                        </td>
                    </tr>
                    <tr>
                        <td style="padding: 10px 0;">
                            <span style="background-color: #ff8c00; color: white; padding: 2px 8px; border-radius: 4px; font-weight: bold; margin-right: 10px;">✔</span> 
                            <span style="font-size: 15px;">Optimisation complète du profil LinkedIn</span>
                        </td>
                    </tr>
                    <tr>
                        <td style="padding: 10px 0;">
                            <span style="background-color: #ff8c00; color: white; padding: 2px 8px; border-radius: 4px; font-weight: bold; margin-right: 10px;">✔</span> 
                            <span style="font-size: 15px;">Stratégies de réseautage et feedback en direct</span>
                        </td>
                    </tr>
                </table>

                <!-- INFO LIEU DYNAMIQUE -->
                <div style="background-color: #f8f9fa; border-left: 4px solid #004a99; padding: 20px; margin-top: 30px;">
                    <p style="margin: 0; font-weight: bold; color: #004a99;">📍 Lieu de l'atelier :</p>
                    <p style="margin: 5px 0 0 0; font-size: 15px; color: #555;">
                        <!-- REMPLACER ICI PAR L'ADRESSE : 
                             Marseille : 39 Rue Sainte Cécile, 13005 Marseille 
                             Aix : Le Mansard B, 2 Pl. Romée de Villeneuve, 13090 Aix-en-Provence 
                        -->
                        <strong>{{INSERER_ICI_ADRESSE_CAMPUS}}</strong>
                    </p>
                </div>

                <!-- CALL TO ACTION -->
                <table width="100%" cellpadding="0" cellspacing="0" style="margin-top: 40px;">
                    <tr>
                        <td align="center">
                            <!-- === ATTENTION : INSERER VOTRE LIEN D'INSCRIPTION CI-DESSOUS === -->
                            <a href="{{VOTRE_LIEN_D_INSCRIPTION_ICI}}" style="background-color: #ff8c00; color: #ffffff; padding: 18px 35px; text-decoration: none; font-size: 18px; font-weight: bold; border-radius: 50px; display: inline-block;">
                                M'inscrire à l'atelier combiné
                            </a>
                        </td>
                    </tr>
                </table>
            </td>
        </tr>

        <!-- FOOTER & RÉSEAUX SOCIAUX -->
        <tr>
            <td style="background-color: #001a38; color: #ffffff; padding: 40px 30px; text-align: center;">
                <p style="font-size: 14px; margin-bottom: 20px; opacity: 0.8;">Suivez les actualités de l'HECG :</p>
                
                <table align="center" cellpadding="0" cellspacing="0">
                    <tr>
                        <!-- LINKEDIN -->
                        <td style="padding: 0 15px;">
                            <a href="https://linkedin.com/in/hecg-aix-marseille-a21232239" target="_blank">
                                <img src="https://cdn-icons-png.flaticon.com/512/174/174857.png" alt="LinkedIn" width="30" style="display: block; filter: brightness(0) invert(1);">
                            </a>
                        </td>
                        <!-- INSTAGRAM -->
                        <td style="padding: 0 15px;">
                            <a href="https://www.instagram.com/hecgecole" target="_blank">
                                <img src="https://cdn-icons-png.flaticon.com/512/174/174855.png" alt="Instagram" width="30" style="display: block; filter: brightness(0) invert(1);">
                            </a>
                        </td>
                        <!-- TIKTOK -->
                        <td style="padding: 0 15px;">
                            <a href="https://www.tiktok.com/@hecgmarseille" target="_blank">
                                <img src="https://cdn-icons-png.flaticon.com/512/3046/3046121.png" alt="TikTok" width="30" style="display: block; filter: brightness(0) invert(1);">
                            </a>
                        </td>
                    </tr>
                </table>

                <div style="margin-top: 30px; padding-top: 20px; border-top: 1px solid rgba(255,255,255,0.1); font-size: 12px; opacity: 0.6;">
                    <p>© 2026 HECG - Hautes Etudes de Comptabilité et de Gestion<br>
                    <a href="https://hecg.fr/" style="color: #ffffff; text-decoration: underline;">www.hecg.fr</a></p>
                </div>
            </td>
        </tr>
    </table>

</body>
</html>`;
}
function getTemplateJPO() {
  return `<!DOCTYPE html>
<html lang="fr">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>JPO HECG - Journée Portes Ouvertes</title>
</head>
<body style="margin: 0; padding: 0; font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; background-color: #f4f7f9; color: #333;">

    <table align="center" border="0" cellpadding="0" cellspacing="0" width="100%" style="max-width: 600px; background-color: #ffffff; margin-top: 20px; border-radius: 8px; overflow: hidden; box-shadow: 0 4px 10px rgba(0,0,0,0.05);">
        
        <!-- HEADER AVEC LOGO (LIEN VERS SITE WEB) -->
        <tr>
            <td align="center" style="padding: 30px 20px;">
                <a href="https://hecg.fr/" target="_blank">
                    <img src="https://hecg.fr/wp-content/uploads/2025/03/LOGO-FORMAT-PNG-1-1.png" alt="Logo HECG" width="180" style="display: block; border: 0;">
                </a>
            </td>
        </tr>

        <!-- HERO SECTION AVEC DÉGRADÉ -->
        <tr>
            <td style="background: linear-gradient(135deg, #004a99 0%, #002a5c 100%); padding: 45px 30px; text-align: center;">
                <h1 style="color: #ffffff; margin: 0; font-size: 28px; font-weight: 700; letter-spacing: -0.5px;">HECG a le plaisir de vous accueillir pour ses JPO</h1>
                <p style="color: #d1e3ff; font-size: 16px; margin-top: 15px;">Venez découvrir nos programmes et rencontrer nos équipes pédagogiques.</p>
            </td>
        </tr>

        <!-- CORPS DU MAIL -->
        <tr>
            <td style="padding: 20px 30px 40px 30px;">
                
                <p style="font-size: 16px; line-height: 1.6; color: #444; text-align: center;">
                    Vous hésitez encore sur votre orientation ? Profitez de cette journée pour poser toutes vos questions et visiter nos infrastructures.
                </p>

                <!-- LISTE DES AVANTAGES -->
                <table width="100%" cellpadding="0" cellspacing="0" style="margin: 10px 0;">
                    <tr>
                        <td style="padding: 10px 0;">
                            <span style="background-color: #ff8c00; color: white; padding: 2px 8px; border-radius: 4px; font-weight: bold; margin-right: 10px;">✔</span> 
                            <span style="font-size: 15px;">Présentation des cursus (Comptabilité, Gestion, Paye...)</span>
                        </td>
                    </tr>
                    <tr>
                        <td style="padding: 10px 0;">
                            <span style="background-color: #ff8c00; color: white; padding: 2px 8px; border-radius: 4px; font-weight: bold; margin-right: 10px;">✔</span> 
                            <span style="font-size: 15px;">Échanges avec nos étudiants et diplômés</span>
                        </td>
                    </tr>
                    <tr>
                        <td style="padding: 10px 0;">
                            <span style="background-color: #ff8c00; color: white; padding: 2px 8px; border-radius: 4px; font-weight: bold; margin-right: 10px;">✔</span> 
                            <span style="font-size: 15px;">Aide à la recherche d'alternance</span>
                        </td>
                    </tr>
                </table>

                <!-- INFO PRATIQUES (DATE, HEURE, LIEU) -->
                <div style="background-color: #f8f9fa; border-left: 4px solid #004a99; padding: 25px; margin-top: 30px; border-radius: 0 4px 4px 0;">
                    <p style="margin: 0; font-weight: bold; color: #004a99; font-size: 18px;">📅 Informations pratiques :</p>
                    <p style="margin: 10px 0 5px 0; font-size: 15px; color: #333;">
                        <strong>Date :</strong> {{INSERER_DATE_ICI}}
                    </p>
                    <p style="margin: 5px 0 5px 0; font-size: 15px; color: #333;">
                        <strong>Horaires :</strong> {{INSERER_HORAIRES_ICI}}
                    </p>
                    <p style="margin: 5px 0 0 0; font-size: 15px; color: #333;">
                        <strong>Campus :</strong> {{INSERER_CAMPUS_ET_ADRESSE_ICI}}
                    </p>
                </div>

                <!-- CALL TO ACTION -->
                <table width="100%" cellpadding="0" cellspacing="0" style="margin-top: 40px;">
                    <tr>
                        <td align="center">
                            <!-- === ATTENTION : INSERER LE LIEN D'INSCRIPTION JPO CI-DESSOUS === -->
                            <a href="{{LIEN_INSCRIPTION_JPO_ICI}}" style="background-color: #ff8c00; color: #ffffff; padding: 18px 35px; text-decoration: none; font-size: 18px; font-weight: bold; border-radius: 50px; display: inline-block; box-shadow: 0 4px 6px rgba(255,140,0,0.3);">
                                Je m'inscris à la JPO
                            </a>
                        </td>
                    </tr>
                </table>
            </td>
        </tr>

        <!-- FOOTER & RÉSEAUX SOCIAUX -->
        <tr>
            <td style="background-color: #001a38; color: #ffffff; padding: 40px 30px; text-align: center;">
                <p style="font-size: 14px; margin-bottom: 20px; opacity: 0.8;">Restez connecté avec l'HECG :</p>
                
                <table align="center" cellpadding="0" cellspacing="0">
                    <tr>
                        <!-- LINKEDIN -->
                        <td style="padding: 0 15px;">
                            <a href="https://linkedin.com/in/hecg-aix-marseille-a21232239" target="_blank">
                                <img src="https://cdn-icons-png.flaticon.com/512/174/174857.png" alt="LinkedIn" width="30" style="display: block; filter: brightness(0) invert(1);">
                            </a>
                        </td>
                        <!-- INSTAGRAM -->
                        <td style="padding: 0 15px;">
                            <a href="https://www.instagram.com/hecgecole" target="_blank">
                                <img src="https://cdn-icons-png.flaticon.com/512/174/174855.png" alt="Instagram" width="30" style="display: block; filter: brightness(0) invert(1);">
                            </a>
                        </td>
                        <!-- TIKTOK -->
                        <td style="padding: 0 15px;">
                            <a href="https://www.tiktok.com/@hecgmarseille" target="_blank">
                                <img src="https://cdn-icons-png.flaticon.com/512/3046/3046121.png" alt="TikTok" width="30" style="display: block; filter: brightness(0) invert(1);">
                            </a>
                        </td>
                    </tr>
                </table>

                <div style="margin-top: 30px; padding-top: 20px; border-top: 1px solid rgba(255,255,255,0.1); font-size: 12px; opacity: 0.6;">
                    <p>© 2026 HECG - Hautes Etudes de Comptabilité et de Gestion<br>
                    <a href="https://hecg.fr/" style="color: #ffffff; text-decoration: underline;">www.hecg.fr</a></p>
                </div>
            </td>
        </tr>
    </table>

</body>
</html>`;
}
function getTemplateSalon() {
  return `<!DOCTYPE html>
<html lang="fr">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>HECG au Salon</title>
</head>
<body style="margin: 0; padding: 0; background-color: #001a38; font-family: 'Segoe UI', Arial, sans-serif;">

    <!-- CONTENEUR PRINCIPAL AVEC DÉGRADÉ DE BLEU -->
    <table align="center" border="0" cellpadding="0" cellspacing="0" width="100%" style="background: linear-gradient(180deg, #004a99 0%, #001a38 100%); min-height: 100vh;">
        <tr>
            <td align="center" style="padding: 40px 10px;">
                
                <table border="0" cellpadding="0" cellspacing="0" width="100%" style="max-width: 600px;">
                    
                    <!-- LOGO -->
                    <tr>
                        <td align="center" style="padding-bottom: 50px;">
                            <a href="https://hecg.fr/" target="_blank">
                                <img src="https://hecg.fr/wp-content/uploads/2025/03/LOGO-FORMAT-PNG-1-1.png" alt="Logo HECG" width="160" style="display: block; border: 0; filter: brightness(0) invert(1);">
                            </a>
                        </td>
                    </tr>

                    <!-- CONTENU VISUEL / PRÉSENTATION -->
                    <tr>
                        <td align="center" style="padding: 0 20px;">
                            <h1 style="color: #ffffff; font-size: 32px; font-weight: 800; line-height: 1.2; margin: 0; letter-spacing: -1px;">
                                Venez nous retrouver.
                            </h1>
                            
                            <div style="width: 50px; height: 4px; background-color: #FF7A00; margin: 25px 0;"></div>
                            
                            <p style="color: #d1e3ff; font-size: 18px; line-height: 1.6; margin: 0; font-weight: 400;">
                                {{TEXTE_ACCROCHE}}
                            </p>
                        </td>
                    </tr>

                    <!-- CARD INFO STYLISÉE -->
                    <tr>
                        <td style="padding: 50px 20px 0 20px;">
                            <table border="0" cellpadding="0" cellspacing="0" width="100%" style="background-color: rgba(255, 255, 255, 0.05); border: 1px solid rgba(255, 255, 255, 0.1); border-radius: 20px; backdrop-filter: blur(10px);">
                                <tr>
                                    <td style="padding: 35px; text-align: center;">
                                        <p style="color: #FF7A00; font-weight: bold; text-transform: uppercase; letter-spacing: 2px; margin: 0 0 15px 0; font-size: 13px;">
                                            Prochain Événement
                                        </p>
                                        <h2 style="color: #ffffff; font-size: 24px; margin: 0; font-weight: 600;">
                                            {{NOM_DU_SALON_OU_EVENEMENT}}
                                        </h2>
                                        
                                        <table border="0" cellpadding="0" cellspacing="0" width="100%" style="margin-top: 25px;">
                                            <tr>
                                                <td align="center" style="color: #ffffff; font-size: 16px; opacity: 0.9;">
                                                    <span style="display: inline-block; padding: 5px 10px; border-radius: 5px; background: rgba(255,255,255,0.1); margin: 5px;"> {{DATE_ET_HORAIRES}}</span>
                                                    <span style="display: inline-block; padding: 5px 10px; border-radius: 5px; background: rgba(255,255,255,0.1); margin: 5px;"> {{LIEU_ET_ADRESSE}}</span>
                                                </td>
                                            </tr>
                                        </table>
                                    </td>
                                </tr>
                            </table>
                        </td>
                    </tr>

                    <!-- BOUTON ACTION -->
                    <tr>
                        <td align="center" style="padding: 50px 20px;">
                            <a href="{{LIEN_INSCRIPTION_ICI}}" style="background-color: #FF7A00; color: #ffffff; padding: 20px 45px; text-decoration: none; font-size: 18px; font-weight: bold; border-radius: 12px; display: inline-block; box-shadow: 0 10px 20px rgba(255, 122, 0, 0.3);">
                                Lien de l'organisateur
                            </a>
                        </td>
                    </tr>

                    <!-- FOOTER & RÉSEAUX -->
                    <tr>
                        <td align="center" style="padding: 40px 20px; border-top: 1px solid rgba(255, 255, 255, 0.1);">
                            <p style="color: #ffffff; font-size: 14px; opacity: 0.6; margin-bottom: 25px;">Retrouvez-nous sur nos réseaux sociaux</p>
                            
                            <table border="0" cellpadding="0" cellspacing="0">
                                <tr>
                                    <td style="padding: 0 15px;">
                                        <a href="https://linkedin.com/in/hecg-aix-marseille-a21232239" target="_blank">
                                            <img src="https://cdn-icons-png.flaticon.com/512/174/174857.png" alt="LinkedIn" width="28" style="filter: brightness(0) invert(1);">
                                        </a>
                                    </td>
                                    <td style="padding: 0 15px;">
                                        <a href="https://www.instagram.com/hecgecole" target="_blank">
                                            <img src="https://cdn-icons-png.flaticon.com/512/174/174855.png" alt="Instagram" width="28" style="filter: brightness(0) invert(1);">
                                        </a>
                                    </td>
                                    <td style="padding: 0 15px;">
                                        <a href="https://www.tiktok.com/@hecgmarseille" target="_blank">
                                            <img src="https://cdn-icons-png.flaticon.com/512/3046/3046121.png" alt="TikTok" width="28" style="filter: brightness(0) invert(1);">
                                        </a>
                                    </td>
                                </tr>
                            </table>

                            <div style="margin-top: 40px; color: #ffffff; font-size: 11px; opacity: 0.4; line-height: 1.5;">
                                © 2026 HECG - Hautes Etudes de Comptabilité et de Gestion<br>
                                <a href="https://hecg.fr/" style="color: #ffffff;">www.hecg.fr</a>
                            </div>
                        </td>
                    </tr>

                </table>
                
            </td>
        </tr>
    </table>

</body>
</html>`;
}

// ==========================================
// PROSPECTS & INSCRIPTIONS
// ==========================================
function handlePublicRegister_(p, ss) {
  // 1. On cherche l'événement dans le NOUVEL onglet
  const sheetCom = ss.getSheetByName("CAMPAGNES_COM");
  const dataCom = sheetCom.getDataRange().getValues();
  let eventName = "Événement inconnu";
  
  for(let i=1; i<dataCom.length; i++) {
    if(String(dataCom[i][0]) === String(p.eventId)) {
      eventName = dataCom[i][1]; // On récupère le Nom de l'événement (colonne B)
      break;
    }
  }

  // 2. On ajoute le prospect dans l'onglet PROSPECTS
  const sheetPros = getSheetSafe_(ss, "PROSPECTS");
  const newId = "PR" + new Date().getTime();
  
  sheetPros.appendRow([
    newId,
    p.nom,
    p.prenom,
    p.email,
    p.tel,
    eventName,             // Source : Le nom de l'atelier/salon
    new Date(),            // Date d'inscription
    p.eventId              // ID de l'événement pour le suivi
  ]);
  _invalidateProspectsCache_();

  return createJsonResponse_({ success: true, message: "Inscription validée" });
}

// Invalide le cache de handleGetProspects_ après toute écriture sur PROSPECTS.
function _invalidateProspectsCache_() {
  try { CacheService.getScriptCache().remove('prospects_v1'); } catch(e) {}
}

function handleGetProspects_(params, ss) {
  // Mise en cache 20s : évite de relire toute la feuille PROSPECTS à chaque ouverture de page.
  return getCachedJsonResponse_('prospects_v1', 20, function() {
    const data = getSheetSafe_(ss, "PROSPECTS").getDataRange().getValues();
    const list = [];
    for(let i=1; i<data.length; i++) if(data[i][0]) list.push({ id: data[i][0], nom: data[i][1], prenom: data[i][2], mail: data[i][3], tel: data[i][4], source: data[i][5], comm: data[i][6] });
    return createJsonResponse_({ success: true, data: list.reverse() });
  });
}

function handleDeleteProspect_(params, ss) {
  const ws = getSheetSafe_(ss, "PROSPECTS"); const d = ws.getDataRange().getValues();
  for(let i=1; i<d.length; i++) {
    if(String(d[i][0]) === params.id) {
      const label = (d[i][2]||"") + " " + (d[i][1]||"") + " — " + (d[i][3]||"");
      _archiveItem_(ss, "Prospect", params.emailAuteur || params.idAuteur, params.motif || "", params.id, { row: d[i], label: label.trim() });
      ws.deleteRow(i+1);
      logAction_(params.idAuteur, params.roleAuteur, "Suppression", "Prospects", params.id, "Prospect supprimé : " + label.trim() + " — Motif : " + (params.motif || "Non précisé"));
      _invalidateProspectsCache_();
      return createJsonResponse_({success: true});
    }
  }
  return createJsonResponse_({success: false});
}

// ==========================================
// TRAMES HTML (NETTOYEES SANS EMOJI)
// ==========================================
function getTemplateCV() {
  return `<!DOCTYPE html>
<html lang="fr">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Atelier CV HECG</title>
</head>
<body style="margin: 0; padding: 0; font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; background-color: #f4f7f9; color: #333;">

    <table align="center" border="0" cellpadding="0" cellspacing="0" width="100%" style="max-width: 600px; background-color: #ffffff; margin-top: 20px; border-radius: 8px; overflow: hidden; box-shadow: 0 4px 10px rgba(0,0,0,0.05);">
        
        <!-- HEADER AVEC LOGO (LIEN VERS SITE WEB) -->
        <tr>
            <td align="center" style="padding: 30px 20px;">
                <a href="https://hecg.fr/" target="_blank">
                    <img src="https://hecg.fr/wp-content/uploads/2025/03/LOGO-FORMAT-PNG-1-1.png" alt="Logo HECG" width="180" style="display: block; border: 0;">
                </a>
            </td>
        </tr>

        <!-- HERO SECTION AVEC DÉGRADÉ -->
        <tr>
            <td style="background: linear-gradient(135deg, #004a99 0%, #002a5c 100%); padding: 40px 30px; text-align: center;">
                <h1 style="color: #ffffff; margin: 0; font-size: 26px; font-weight: 700; letter-spacing: -0.5px;">Transformez votre CV en aimant à recruteurs </h1>
                <p style="color: #d1e3ff; font-size: 16px; margin-top: 15px;">Participez à nos ateliers exclusifs pour décrocher votre prochaine alternance.</p>
            </td>
        </tr>

        <!-- CORPS DU MAIL -->
        <tr>
            <td style="padding: 20px 30px 40px 30px;">
                
                <!-- LISTE À PUCES STYLISÉE -->
                <table width="100%" cellpadding="0" cellspacing="0" style="margin: 10px 0;">
                    <tr>
                        <td style="padding: 10px 0;">
                            <span style="background-color: #ff8c00; color: white; padding: 2px 8px; border-radius: 4px; font-weight: bold; margin-right: 10px;">✔</span> 
                            <span style="font-size: 15px;">Mise en page pro et moderne aux couleurs de l'établissement</span>
                        </td>
                    </tr>
                    <tr>
                        <td style="padding: 10px 0;">
                            <span style="background-color: #ff8c00; color: white; padding: 2px 8px; border-radius: 4px; font-weight: bold; margin-right: 10px;">✔</span> 
                            <span style="font-size: 15px;">Mots-clés stratégiques pour les recruteurs</span>
                        </td>
                    </tr>
                    <tr>
                        <td style="padding: 10px 0;">
                            <span style="background-color: #ff8c00; color: white; padding: 2px 8px; border-radius: 4px; font-weight: bold; margin-right: 10px;">✔</span> 
                            <span style="font-size: 15px;">Feedback personnalisé en direct</span>
                        </td>
                    </tr>
                </table>

                <!-- INFO LIEU DYNAMIQUE -->
                <div style="background-color: #f8f9fa; border-left: 4px solid #004a99; padding: 20px; margin-top: 30px;">
                    <p style="margin: 0; font-weight: bold; color: #004a99;"> Lieu de l'atelier :</p>
                    <p style="margin: 5px 0 0 0; font-size: 15px; color: #555;">
                        <!-- REMPLACER ICI PAR L'ADRESSE : 
                             Marseille : 39 Rue Sainte Cécile, 13005 Marseille 
                             Aix : Le Mansard B, 2 Pl. Romée de Villeneuve, 13090 Aix-en-Provence 
                        -->
                        <strong>{{INSERER_ICI_ADRESSE_CAMPUS}}</strong>
                    </p>
                </div>

                <!-- CALL TO ACTION -->
                <table width="100%" cellpadding="0" cellspacing="0" style="margin-top: 40px;">
                    <tr>
                        <td align="center">
                            <!-- === ATTENTION : INSERER VOTRE LIEN D'INSCRIPTION CI-DESSOUS === -->
                            <a href="{{VOTRE_LIEN_D_INSCRIPTION_ICI}}" style="background-color: #ff8c00; color: #ffffff; padding: 18px 35px; text-decoration: none; font-size: 18px; font-weight: bold; border-radius: 50px; display: inline-block;">
                                M'inscrire à l'atelier
                            </a>
                        </td>
                    </tr>
                </table>
            </td>
        </tr>

        <!-- FOOTER & RÉSEAUX SOCIAUX -->
        <tr>
            <td style="background-color: #001a38; color: #ffffff; padding: 40px 30px; text-align: center;">
                <p style="font-size: 14px; margin-bottom: 20px; opacity: 0.8;">Suivez les actualités de l'HECG :</p>
                
                <table align="center" cellpadding="0" cellspacing="0">
                    <tr>
                        <!-- LINKEDIN -->
                        <td style="padding: 0 15px;">
                            <a href="https://linkedin.com/in/hecg-aix-marseille-a21232239" target="_blank">
                                <img src="https://cdn-icons-png.flaticon.com/512/174/174857.png" alt="LinkedIn" width="30" style="display: block; filter: brightness(0) invert(1);">
                            </a>
                        </td>
                        <!-- INSTAGRAM -->
                        <td style="padding: 0 15px;">
                            <a href="https://www.instagram.com/hecgecole" target="_blank">
                                <img src="https://cdn-icons-png.flaticon.com/512/174/174855.png" alt="Instagram" width="30" style="display: block; filter: brightness(0) invert(1);">
                            </a>
                        </td>
                        <!-- TIKTOK -->
                        <td style="padding: 0 15px;">
                            <a href="https://www.tiktok.com/@hecgmarseille" target="_blank">
                                <img src="https://cdn-icons-png.flaticon.com/512/3046/3046121.png" alt="TikTok" width="30" style="display: block; filter: brightness(0) invert(1);">
                            </a>
                        </td>
                    </tr>
                </table>

                <div style="margin-top: 30px; padding-top: 20px; border-top: 1px solid rgba(255,255,255,0.1); font-size: 12px; opacity: 0.6;">
                    <p>© 2026 HECG - Hautes Etudes de Comptabilité et de Gestion<br>
                    <a href="https://hecg.fr/" style="color: #ffffff; text-decoration: underline;">www.hecg.fr</a></p>
                </div>
            </td>
        </tr>
    </table>

</body>
</html>`;
}
function getTemplateLinkedIn() {
  return `<!DOCTYPE html>
<html lang="fr">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Atelier LinkedIn HECG</title>
</head>
<body style="margin: 0; padding: 0; font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; background-color: #f4f7f9; color: #333;">

    <table align="center" border="0" cellpadding="0" cellspacing="0" width="100%" style="max-width: 600px; background-color: #ffffff; margin-top: 20px; border-radius: 8px; overflow: hidden; box-shadow: 0 4px 10px rgba(0,0,0,0.05);">
        
        <!-- HEADER AVEC LOGO (LIEN VERS SITE WEB) -->
        <tr>
            <td align="center" style="padding: 30px 20px;">
                <a href="https://hecg.fr/" target="_blank">
                    <img src="https://hecg.fr/wp-content/uploads/2025/03/LOGO-FORMAT-PNG-1-1.png" alt="Logo HECG" width="180" style="display: block; border: 0;">
                </a>
            </td>
        </tr>

        <!-- HERO SECTION AVEC DÉGRADÉ -->
        <tr>
            <td style="background: linear-gradient(135deg, #004a99 0%, #002a5c 100%); padding: 40px 30px; text-align: center;">
                <h1 style="color: #ffffff; margin: 0; font-size: 26px; font-weight: 700; letter-spacing: -0.5px;">Devenez incontournable sur LinkedIn </h1>
                <p style="color: #d1e3ff; font-size: 16px; margin-top: 15px;">Participez à nos ateliers exclusifs pour décrocher votre prochaine alternance.</p>
            </td>
        </tr>

        <!-- CORPS DU MAIL -->
        <tr>
            <td style="padding: 20px 30px 40px 30px;">
                
                <!-- LISTE À PUCES STYLISÉE -->
                <table width="100%" cellpadding="0" cellspacing="0" style="margin: 10px 0;">
                    <tr>
                        <td style="padding: 10px 0;">
                            <span style="background-color: #ff8c00; color: white; padding: 2px 8px; border-radius: 4px; font-weight: bold; margin-right: 10px;">✔</span> 
                            <span style="font-size: 15px;">Profil pro et moderne aux couleurs de l'établissement</span>
                        </td>
                    </tr>
                    <tr>
                        <td style="padding: 10px 0;">
                            <span style="background-color: #ff8c00; color: white; padding: 2px 8px; border-radius: 4px; font-weight: bold; margin-right: 10px;">✔</span> 
                            <span style="font-size: 15px;">Maîtrise des outils de réseautage stratégique</span>
                        </td>
                    </tr>
                    <tr>
                        <td style="padding: 10px 0;">
                            <span style="background-color: #ff8c00; color: white; padding: 2px 8px; border-radius: 4px; font-weight: bold; margin-right: 10px;">✔</span> 
                            <span style="font-size: 15px;">Feedback personnalisé sur votre profil en direct</span>
                        </td>
                    </tr>
                </table>

                <!-- INFO LIEU DYNAMIQUE -->
                <div style="background-color: #f8f9fa; border-left: 4px solid #004a99; padding: 20px; margin-top: 30px;">
                    <p style="margin: 0; font-weight: bold; color: #004a99;"> Lieu de l'atelier :</p>
                    <p style="margin: 5px 0 0 0; font-size: 15px; color: #555;">
                        <!-- REMPLACER ICI PAR L'ADRESSE : 
                             Marseille : 39 Rue Sainte Cécile, 13005 Marseille 
                             Aix : Le Mansard B, 2 Pl. Romée de Villeneuve, 13090 Aix-en-Provence 
                        -->
                        <strong>{{INSERER_ICI_ADRESSE_CAMPUS}}</strong>
                    </p>
                </div>

                <!-- CALL TO ACTION -->
                <table width="100%" cellpadding="0" cellspacing="0" style="margin-top: 40px;">
                    <tr>
                        <td align="center">
                            <!-- === ATTENTION : INSERER VOTRE LIEN D'INSCRIPTION CI-DESSOUS === -->
                            <a href="{{VOTRE_LIEN_D_INSCRIPTION_ICI}}" style="background-color: #ff8c00; color: #ffffff; padding: 18px 35px; text-decoration: none; font-size: 18px; font-weight: bold; border-radius: 50px; display: inline-block;">
                                M'inscrire à l'atelier
                            </a>
                        </td>
                    </tr>
                </table>
            </td>
        </tr>

        <!-- FOOTER & RÉSEAUX SOCIAUX -->
        <tr>
            <td style="background-color: #001a38; color: #ffffff; padding: 40px 30px; text-align: center;">
                <p style="font-size: 14px; margin-bottom: 20px; opacity: 0.8;">Suivez les actualités de l'HECG :</p>
                
                <table align="center" cellpadding="0" cellspacing="0">
                    <tr>
                        <!-- LINKEDIN -->
                        <td style="padding: 0 15px;">
                            <a href="https://linkedin.com/in/hecg-aix-marseille-a21232239" target="_blank">
                                <img src="https://cdn-icons-png.flaticon.com/512/174/174857.png" alt="LinkedIn" width="30" style="display: block; filter: brightness(0) invert(1);">
                            </a>
                        </td>
                        <!-- INSTAGRAM -->
                        <td style="padding: 0 15px;">
                            <a href="https://www.instagram.com/hecgecole" target="_blank">
                                <img src="https://cdn-icons-png.flaticon.com/512/174/174855.png" alt="Instagram" width="30" style="display: block; filter: brightness(0) invert(1);">
                            </a>
                        </td>
                        <!-- TIKTOK -->
                        <td style="padding: 0 15px;">
                            <a href="https://www.tiktok.com/@hecgmarseille" target="_blank">
                                <img src="https://cdn-icons-png.flaticon.com/512/3046/3046121.png" alt="TikTok" width="30" style="display: block; filter: brightness(0) invert(1);">
                            </a>
                        </td>
                    </tr>
                </table>

                <div style="margin-top: 30px; padding-top: 20px; border-top: 1px solid rgba(255,255,255,0.1); font-size: 12px; opacity: 0.6;">
                    <p>© 2026 HECG - Hautes Etudes de Comptabilité et de Gestion<br>
                    <a href="https://hecg.fr/" style="color: #ffffff; text-decoration: underline;">www.hecg.fr</a></p>
                </div>
            </td>
        </tr>
    </table>

</body>
</html>`;
}
function getTemplateMixte() {
  return `<!DOCTYPE html>
<html lang="fr">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Atelier CV & LinkedIn HECG</title>
</head>
<body style="margin: 0; padding: 0; font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; background-color: #f4f7f9; color: #333;">

    <table align="center" border="0" cellpadding="0" cellspacing="0" width="100%" style="max-width: 600px; background-color: #ffffff; margin-top: 20px; border-radius: 8px; overflow: hidden; box-shadow: 0 4px 10px rgba(0,0,0,0.05);">
        
        <!-- HEADER AVEC LOGO (LIEN VERS SITE WEB) -->
        <tr>
            <td align="center" style="padding: 30px 20px;">
                <a href="https://hecg.fr/" target="_blank">
                    <img src="https://hecg.fr/wp-content/uploads/2025/03/LOGO-FORMAT-PNG-1-1.png" alt="Logo HECG" width="180" style="display: block; border: 0;">
                </a>
            </td>
        </tr>

        <!-- HERO SECTION AVEC DÉGRADÉ -->
        <tr>
            <td style="background: linear-gradient(135deg, #004a99 0%, #002a5c 100%); padding: 40px 30px; text-align: center;">
                <h1 style="color: #ffffff; margin: 0; font-size: 26px; font-weight: 700; letter-spacing: -0.5px;">Boostez votre visibilité : CV & LinkedIn </h1>
                <p style="color: #d1e3ff; font-size: 16px; margin-top: 15px;">Un atelier combiné exclusif pour décrocher votre prochaine alternance.</p>
            </td>
        </tr>

        <!-- CORPS DU MAIL -->
        <tr>
            <td style="padding: 20px 30px 40px 30px;">
                
                <!-- LISTE À PUCES STYLISÉE -->
                <table width="100%" cellpadding="0" cellspacing="0" style="margin: 10px 0;">
                    <tr>
                        <td style="padding: 10px 0;">
                            <span style="background-color: #ff8c00; color: white; padding: 2px 8px; border-radius: 4px; font-weight: bold; margin-right: 10px;">✔</span> 
                            <span style="font-size: 15px;">CV pro aux couleurs de l'établissement</span>
                        </td>
                    </tr>
                    <tr>
                        <td style="padding: 10px 0;">
                            <span style="background-color: #ff8c00; color: white; padding: 2px 8px; border-radius: 4px; font-weight: bold; margin-right: 10px;">✔</span> 
                            <span style="font-size: 15px;">Optimisation complète du profil LinkedIn</span>
                        </td>
                    </tr>
                    <tr>
                        <td style="padding: 10px 0;">
                            <span style="background-color: #ff8c00; color: white; padding: 2px 8px; border-radius: 4px; font-weight: bold; margin-right: 10px;">✔</span> 
                            <span style="font-size: 15px;">Stratégies de réseautage et feedback en direct</span>
                        </td>
                    </tr>
                </table>

                <!-- INFO LIEU DYNAMIQUE -->
                <div style="background-color: #f8f9fa; border-left: 4px solid #004a99; padding: 20px; margin-top: 30px;">
                    <p style="margin: 0; font-weight: bold; color: #004a99;"> Lieu de l'atelier :</p>
                    <p style="margin: 5px 0 0 0; font-size: 15px; color: #555;">
                        <!-- REMPLACER ICI PAR L'ADRESSE : 
                             Marseille : 39 Rue Sainte Cécile, 13005 Marseille 
                             Aix : Le Mansard B, 2 Pl. Romée de Villeneuve, 13090 Aix-en-Provence 
                        -->
                        <strong>{{INSERER_ICI_ADRESSE_CAMPUS}}</strong>
                    </p>
                </div>

                <!-- CALL TO ACTION -->
                <table width="100%" cellpadding="0" cellspacing="0" style="margin-top: 40px;">
                    <tr>
                        <td align="center">
                            <!-- === ATTENTION : INSERER VOTRE LIEN D'INSCRIPTION CI-DESSOUS === -->
                            <a href="{{VOTRE_LIEN_D_INSCRIPTION_ICI}}" style="background-color: #ff8c00; color: #ffffff; padding: 18px 35px; text-decoration: none; font-size: 18px; font-weight: bold; border-radius: 50px; display: inline-block;">
                                M'inscrire à l'atelier combiné
                            </a>
                        </td>
                    </tr>
                </table>
            </td>
        </tr>

        <!-- FOOTER & RÉSEAUX SOCIAUX -->
        <tr>
            <td style="background-color: #001a38; color: #ffffff; padding: 40px 30px; text-align: center;">
                <p style="font-size: 14px; margin-bottom: 20px; opacity: 0.8;">Suivez les actualités de l'HECG :</p>
                
                <table align="center" cellpadding="0" cellspacing="0">
                    <tr>
                        <!-- LINKEDIN -->
                        <td style="padding: 0 15px;">
                            <a href="https://linkedin.com/in/hecg-aix-marseille-a21232239" target="_blank">
                                <img src="https://cdn-icons-png.flaticon.com/512/174/174857.png" alt="LinkedIn" width="30" style="display: block; filter: brightness(0) invert(1);">
                            </a>
                        </td>
                        <!-- INSTAGRAM -->
                        <td style="padding: 0 15px;">
                            <a href="https://www.instagram.com/hecgecole" target="_blank">
                                <img src="https://cdn-icons-png.flaticon.com/512/174/174855.png" alt="Instagram" width="30" style="display: block; filter: brightness(0) invert(1);">
                            </a>
                        </td>
                        <!-- TIKTOK -->
                        <td style="padding: 0 15px;">
                            <a href="https://www.tiktok.com/@hecgmarseille" target="_blank">
                                <img src="https://cdn-icons-png.flaticon.com/512/3046/3046121.png" alt="TikTok" width="30" style="display: block; filter: brightness(0) invert(1);">
                            </a>
                        </td>
                    </tr>
                </table>

                <div style="margin-top: 30px; padding-top: 20px; border-top: 1px solid rgba(255,255,255,0.1); font-size: 12px; opacity: 0.6;">
                    <p>© 2026 HECG - Hautes Etudes de Comptabilité et de Gestion<br>
                    <a href="https://hecg.fr/" style="color: #ffffff; text-decoration: underline;">www.hecg.fr</a></p>
                </div>
            </td>
        </tr>
    </table>

</body>
</html>`;
}
function getTemplateJPO() {
  return `<!DOCTYPE html>
<html lang="fr">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>JPO HECG - Journée Portes Ouvertes</title>
</head>
<body style="margin: 0; padding: 0; font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; background-color: #f4f7f9; color: #333;">

    <table align="center" border="0" cellpadding="0" cellspacing="0" width="100%" style="max-width: 600px; background-color: #ffffff; margin-top: 20px; border-radius: 8px; overflow: hidden; box-shadow: 0 4px 10px rgba(0,0,0,0.05);">
        
        <!-- HEADER AVEC LOGO (LIEN VERS SITE WEB) -->
        <tr>
            <td align="center" style="padding: 30px 20px;">
                <a href="https://hecg.fr/" target="_blank">
                    <img src="https://hecg.fr/wp-content/uploads/2025/03/LOGO-FORMAT-PNG-1-1.png" alt="Logo HECG" width="180" style="display: block; border: 0;">
                </a>
            </td>
        </tr>

        <!-- HERO SECTION AVEC DÉGRADÉ -->
        <tr>
            <td style="background: linear-gradient(135deg, #004a99 0%, #002a5c 100%); padding: 45px 30px; text-align: center;">
                <h1 style="color: #ffffff; margin: 0; font-size: 28px; font-weight: 700; letter-spacing: -0.5px;">HECG a le plaisir de vous accueillir pour ses JPO</h1>
                <p style="color: #d1e3ff; font-size: 16px; margin-top: 15px;">Venez découvrir nos programmes et rencontrer nos équipes pédagogiques.</p>
            </td>
        </tr>

        <!-- CORPS DU MAIL -->
        <tr>
            <td style="padding: 20px 30px 40px 30px;">
                
                <p style="font-size: 16px; line-height: 1.6; color: #444; text-align: center;">
                    Vous hésitez encore sur votre orientation ? Profitez de cette journée pour poser toutes vos questions et visiter nos infrastructures.
                </p>

                <!-- LISTE DES AVANTAGES -->
                <table width="100%" cellpadding="0" cellspacing="0" style="margin: 10px 0;">
                    <tr>
                        <td style="padding: 10px 0;">
                            <span style="background-color: #ff8c00; color: white; padding: 2px 8px; border-radius: 4px; font-weight: bold; margin-right: 10px;">✔</span> 
                            <span style="font-size: 15px;">Présentation des cursus (Comptabilité, Gestion, Paye...)</span>
                        </td>
                    </tr>
                    <tr>
                        <td style="padding: 10px 0;">
                            <span style="background-color: #ff8c00; color: white; padding: 2px 8px; border-radius: 4px; font-weight: bold; margin-right: 10px;">✔</span> 
                            <span style="font-size: 15px;">Échanges avec nos étudiants et diplômés</span>
                        </td>
                    </tr>
                    <tr>
                        <td style="padding: 10px 0;">
                            <span style="background-color: #ff8c00; color: white; padding: 2px 8px; border-radius: 4px; font-weight: bold; margin-right: 10px;">✔</span> 
                            <span style="font-size: 15px;">Aide à la recherche d'alternance</span>
                        </td>
                    </tr>
                </table>

                <!-- INFO PRATIQUES (DATE, HEURE, LIEU) -->
                <div style="background-color: #f8f9fa; border-left: 4px solid #004a99; padding: 25px; margin-top: 30px; border-radius: 0 4px 4px 0;">
                    <p style="margin: 0; font-weight: bold; color: #004a99; font-size: 18px;"> Informations pratiques :</p>
                    <p style="margin: 10px 0 5px 0; font-size: 15px; color: #333;">
                        <strong>Date :</strong> {{INSERER_DATE_ICI}}
                    </p>
                    <p style="margin: 5px 0 5px 0; font-size: 15px; color: #333;">
                        <strong>Horaires :</strong> {{INSERER_HORAIRES_ICI}}
                    </p>
                    <p style="margin: 5px 0 0 0; font-size: 15px; color: #333;">
                        <strong>Campus :</strong> {{INSERER_CAMPUS_ET_ADRESSE_ICI}}
                    </p>
                </div>

                <!-- CALL TO ACTION -->
                <table width="100%" cellpadding="0" cellspacing="0" style="margin-top: 40px;">
                    <tr>
                        <td align="center">
                            <!-- === ATTENTION : INSERER LE LIEN D'INSCRIPTION JPO CI-DESSOUS === -->
                            <a href="{{LIEN_INSCRIPTION_JPO_ICI}}" style="background-color: #ff8c00; color: #ffffff; padding: 18px 35px; text-decoration: none; font-size: 18px; font-weight: bold; border-radius: 50px; display: inline-block; box-shadow: 0 4px 6px rgba(255,140,0,0.3);">
                                Je m'inscris à la JPO
                            </a>
                        </td>
                    </tr>
                </table>
            </td>
        </tr>

        <!-- FOOTER & RÉSEAUX SOCIAUX -->
        <tr>
            <td style="background-color: #001a38; color: #ffffff; padding: 40px 30px; text-align: center;">
                <p style="font-size: 14px; margin-bottom: 20px; opacity: 0.8;">Restez connecté avec l'HECG :</p>
                
                <table align="center" cellpadding="0" cellspacing="0">
                    <tr>
                        <!-- LINKEDIN -->
                        <td style="padding: 0 15px;">
                            <a href="https://linkedin.com/in/hecg-aix-marseille-a21232239" target="_blank">
                                <img src="https://cdn-icons-png.flaticon.com/512/174/174857.png" alt="LinkedIn" width="30" style="display: block; filter: brightness(0) invert(1);">
                            </a>
                        </td>
                        <!-- INSTAGRAM -->
                        <td style="padding: 0 15px;">
                            <a href="https://www.instagram.com/hecgecole" target="_blank">
                                <img src="https://cdn-icons-png.flaticon.com/512/174/174855.png" alt="Instagram" width="30" style="display: block; filter: brightness(0) invert(1);">
                            </a>
                        </td>
                        <!-- TIKTOK -->
                        <td style="padding: 0 15px;">
                            <a href="https://www.tiktok.com/@hecgmarseille" target="_blank">
                                <img src="https://cdn-icons-png.flaticon.com/512/3046/3046121.png" alt="TikTok" width="30" style="display: block; filter: brightness(0) invert(1);">
                            </a>
                        </td>
                    </tr>
                </table>

                <div style="margin-top: 30px; padding-top: 20px; border-top: 1px solid rgba(255,255,255,0.1); font-size: 12px; opacity: 0.6;">
                    <p>© 2026 HECG - Hautes Etudes de Comptabilité et de Gestion<br>
                    <a href="https://hecg.fr/" style="color: #ffffff; text-decoration: underline;">www.hecg.fr</a></p>
                </div>
            </td>
        </tr>
    </table>

</body>
</html>`;
}
function getTemplateSalon() {
  return `<!DOCTYPE html>
<html lang="fr">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>HECG au Salon</title>
</head>
<body style="margin: 0; padding: 0; background-color: #001a38; font-family: 'Segoe UI', Arial, sans-serif;">

    <!-- CONTENEUR PRINCIPAL AVEC DÉGRADÉ DE BLEU -->
    <table align="center" border="0" cellpadding="0" cellspacing="0" width="100%" style="background: linear-gradient(180deg, #004a99 0%, #001a38 100%); min-height: 100vh;">
        <tr>
            <td align="center" style="padding: 40px 10px;">
                
                <table border="0" cellpadding="0" cellspacing="0" width="100%" style="max-width: 600px;">
                    
                    <!-- LOGO -->
                    <tr>
                        <td align="center" style="padding-bottom: 50px;">
                            <a href="https://hecg.fr/" target="_blank">
                                <img src="https://hecg.fr/wp-content/uploads/2025/03/LOGO-FORMAT-PNG-1-1.png" alt="Logo HECG" width="160" style="display: block; border: 0; filter: brightness(0) invert(1);">
                            </a>
                        </td>
                    </tr>

                    <!-- CONTENU VISUEL / PRÉSENTATION -->
                    <tr>
                        <td align="center" style="padding: 0 20px;">
                            <h1 style="color: #ffffff; font-size: 32px; font-weight: 800; line-height: 1.2; margin: 0; letter-spacing: -1px;">
                                Venez nous retrouver.
                            </h1>
                            
                            <div style="width: 50px; height: 4px; background-color: #FF7A00; margin: 25px 0;"></div>
                            
                            <p style="color: #d1e3ff; font-size: 18px; line-height: 1.6; margin: 0; font-weight: 400;">
                                {{TEXTE_ACCROCHE}}
                            </p>
                        </td>
                    </tr>

                    <!-- CARD INFO STYLISÉE -->
                    <tr>
                        <td style="padding: 50px 20px 0 20px;">
                            <table border="0" cellpadding="0" cellspacing="0" width="100%" style="background-color: rgba(255, 255, 255, 0.05); border: 1px solid rgba(255, 255, 255, 0.1); border-radius: 20px; backdrop-filter: blur(10px);">
                                <tr>
                                    <td style="padding: 35px; text-align: center;">
                                        <p style="color: #FF7A00; font-weight: bold; text-transform: uppercase; letter-spacing: 2px; margin: 0 0 15px 0; font-size: 13px;">
                                            Prochain Événement
                                        </p>
                                        <h2 style="color: #ffffff; font-size: 24px; margin: 0; font-weight: 600;">
                                            {{NOM_DU_SALON_OU_EVENEMENT}}
                                        </h2>
                                        
                                        <table border="0" cellpadding="0" cellspacing="0" width="100%" style="margin-top: 25px;">
                                            <tr>
                                                <td align="center" style="color: #ffffff; font-size: 16px; opacity: 0.9;">
                                                    <span style="display: inline-block; padding: 5px 10px; border-radius: 5px; background: rgba(255,255,255,0.1); margin: 5px;"> {{DATE_ET_HORAIRES}}</span>
                                                    <span style="display: inline-block; padding: 5px 10px; border-radius: 5px; background: rgba(255,255,255,0.1); margin: 5px;"> {{LIEU_ET_ADRESSE}}</span>
                                                </td>
                                            </tr>
                                        </table>
                                    </td>
                                </tr>
                            </table>
                        </td>
                    </tr>

                    <!-- BOUTON ACTION -->
                    <tr>
                        <td align="center" style="padding: 50px 20px;">
                            <a href="{{LIEN_INSCRIPTION_ICI}}" style="background-color: #FF7A00; color: #ffffff; padding: 20px 45px; text-decoration: none; font-size: 18px; font-weight: bold; border-radius: 12px; display: inline-block; box-shadow: 0 10px 20px rgba(255, 122, 0, 0.3);">
                                Lien de l'organisateur
                            </a>
                        </td>
                    </tr>

                    <!-- FOOTER & RÉSEAUX -->
                    <tr>
                        <td align="center" style="padding: 40px 20px; border-top: 1px solid rgba(255, 255, 255, 0.1);">
                            <p style="color: #ffffff; font-size: 14px; opacity: 0.6; margin-bottom: 25px;">Retrouvez-nous sur nos réseaux sociaux</p>
                            
                            <table border="0" cellpadding="0" cellspacing="0">
                                <tr>
                                    <td style="padding: 0 15px;">
                                        <a href="https://linkedin.com/in/hecg-aix-marseille-a21232239" target="_blank">
                                            <img src="https://cdn-icons-png.flaticon.com/512/174/174857.png" alt="LinkedIn" width="28" style="filter: brightness(0) invert(1);">
                                        </a>
                                    </td>
                                    <td style="padding: 0 15px;">
                                        <a href="https://www.instagram.com/hecgecole" target="_blank">
                                            <img src="https://cdn-icons-png.flaticon.com/512/174/174855.png" alt="Instagram" width="28" style="filter: brightness(0) invert(1);">
                                        </a>
                                    </td>
                                    <td style="padding: 0 15px;">
                                        <a href="https://www.tiktok.com/@hecgmarseille" target="_blank">
                                            <img src="https://cdn-icons-png.flaticon.com/512/3046/3046121.png" alt="TikTok" width="28" style="filter: brightness(0) invert(1);">
                                        </a>
                                    </td>
                                </tr>
                            </table>

                            <div style="margin-top: 40px; color: #ffffff; font-size: 11px; opacity: 0.4; line-height: 1.5;">
                                © 2026 HECG - Hautes Etudes de Comptabilité et de Gestion<br>
                                <a href="https://hecg.fr/" style="color: #ffffff;">www.hecg.fr</a>
                            </div>
                        </td>
                    </tr>

                </table>
                
            </td>
        </tr>
    </table>

</body>
</html>`;
}
// ==========================================
// VALIDATION DES PRÉSENCES ET MISE À JOUR AUTO
// ==========================================
function handleMarkPresence_(p, ss) {
  // 1. Mise à jour de l'onglet INSCRIPTIONS (Le Pointage)
  const sI = getSheetSafe_(ss, "INSCRIPTIONS");
  const dI = sI.getDataRange().getValues();
  let participantTrouve = false;

  for(let i=1; i<dI.length; i++) {
    // On valide la présence en utilisant l'email d'origine (celui de l'inscription)
    if(dI[i][0] === p.eventId && String(dI[i][1]).toLowerCase().trim() === String(p.emailOriginal).toLowerCase().trim()) {
      sI.getRange(i+1, 6).setValue("Présent"); // Colonne F
      participantTrouve = true;
      break;
    }
  }

  // 2. Rapprochement et mise à jour de l'onglet ETUDIANTS
  const sE = getSheetSafe_(ss, "ETUDIANTS");
  const dE = sE.getDataRange().getValues();
  let etudiantMisAJour = false;
  
  // On utilise l'email de rapprochement (soit l'original, soit celui forcé par l'équipe Com)
  const targetEmail = String(p.emailEtudiant).toLowerCase().trim();

  for(let j=1; j<dE.length; j++) {
    const mailEtu = String(dE[j][4] || "").toLowerCase().trim(); // Colonne E

    if (mailEtu === targetEmail && mailEtu !== "") {
      // ÉTUDIANT TROUVÉ ! On met à jour selon le type d'événement
      const typeEvt = p.typeEvt || "";
      
      if (typeEvt.includes("CV") || typeEvt === "Atelier Mixte") {
        sE.getRange(j+1, 16).setValue("Oui"); // Colonne P (Fait CV)
      }
      if (typeEvt.includes("LinkedIn") || typeEvt === "Atelier Mixte") {
        sE.getRange(j+1, 17).setValue("Oui"); // Colonne Q (Fait LinkedIn)
      }
      
      // On ajoute une petite note dans son carnet de route pour garder l'historique
      getSheetSafe_(ss, "Carnet_route").appendRow([dE[j][0], "Système Auto", new Date(), `📍 A participé à l'événement : ${typeEvt}. Profil mis à jour.`]);
      
      etudiantMisAJour = true;
      break;
    }
  }

  // 3. Retour d'information à l'interface
  if (participantTrouve) {
    if (etudiantMisAJour) {
      return createJsonResponse_({ success: true, message: "Présence validée et profil étudiant mis à jour avec succès !" });
    } else {
      return createJsonResponse_({ success: true, message: "Présence validée (Prospect externe ou étudiant non trouvé dans la base)." });
    }
  } else {
    return createJsonResponse_({ success: false, message: "Inscrit introuvable pour cet événement." });
  }
}
// Invalide le cache de handleGetComEvents_ après toute écriture sur CAMPAGNES_COM.
function _invalidateComEventsCache_() {
  try { CacheService.getScriptCache().remove('com_events_v1'); } catch(e) {}
}

function handleGetComEvents_(p, ss) {
  // Mise en cache 20s : évite de relire toute la feuille CAMPAGNES_COM à chaque ouverture.
  return getCachedJsonResponse_('com_events_v1', 20, function() {
  const sheet = ss.getSheetByName("CAMPAGNES_COM");
  if (!sheet) return createJsonResponse_({ success: true, data: [] });

  const data = sheet.getDataRange().getValues();
  const list = [];
  for(let i = 1; i < data.length; i++) {
    if(!data[i][0]) continue;
    const row = data[i]; // <-- LIGNE CRUCIALE AJOUTÉE ICI
    list.push({
                id: row[0],
                nom: row[1],
                objet: row[2],
                cible: row[4],
                type: row[5],
                dateEvt: row[12],
                campus: row[11],
                statut: row[7],
                pjUrl: row[8],
                flyerUrl: row[9],
                lienExterne: row[10],
                horaires: row[13],
                emailsLibres: row[14],
                accroche: row[15] // <-- AJOUTÉ ICI (Colonne P)
            });
  }
  return createJsonResponse_({ success: true, data: list.reverse() });
  });
}

function handleSaveComEvent_(p, ss) {
  let sheet = ss.getSheetByName("CAMPAGNES_COM");
  if (!sheet) {
    sheet = ss.insertSheet("CAMPAGNES_COM");
    sheet.appendRow(["ID","Nom","Objet","Corps_Accroche","Cible","Type_Action","Dernier_Envoi","Statut","PJ_URL","Flyer_URL","Lien_Externe","Campus","Date_Evt","Horaires","Emails_Libres","Accroche"]);
  }
  
  const isNew = !p.id;
  const id = isNew ? "COM" + new Date().getTime() : p.id;
  const cibleStr = typeof p.cible === 'object' ? JSON.stringify(p.cible) : p.cible;
  
  const rowData = [
    id, p.nom, p.objet, "", cibleStr, p.type, 
    p.dernierEnvoi || "", p.statut || "Brouillon", p.pjUrl || "", p.flyerUrl || "", 
    p.lienExterne || "", p.campus, p.dateEvt, p.horaires, p.emailsLibres || "", 
    p.accroche || "" // <-- ACCROCHE BIEN PLACÉE EN 16ÈME POSITION (COLONNE P)
  ];

  if (isNew) {
    sheet.appendRow(rowData);
  } else {
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === id) {
        sheet.getRange(i + 1, 1, 1, rowData.length).setValues([rowData]);
        break;
      }
    }
  }
  const evtDateStr = p.dateEvt ? new Date(p.dateEvt).toLocaleDateString('fr-FR') : "sans date";
  const logDetail = (p.nom || "Événement") + " | Type: " + (p.type || "?") + " | Date: " + evtDateStr + " | Statut: " + (p.statut || "Brouillon");
  logAction_(p.idAuteur, p.roleAuteur, isNew ? "Création" : "Modification", "Com & Événements", id, logDetail);
  _invalidateComEventsCache_();
  return createJsonResponse_({ success: true, message: "Événement enregistré avec succès." });
}

// CETTE FONCTION EST LE POINT D'ENTRÉE UNIQUE POUR LE FORMULAIRE
function doPostManual(json) {
  try {
    var p = _sansFormule_(_sansBalises_(JSON.parse(json)));
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    
    // On récupère le nom de l'événement dans CAMPAGNES_COM
    var sheetCom = ss.getSheetByName("CAMPAGNES_COM");
    var eventName = "Événement direct";
    if (sheetCom) {
      var dataCom = sheetCom.getDataRange().getValues();
      for (var i = 1; i < dataCom.length; i++) {
        if (String(dataCom[i][0]) === String(p.eventId)) {
          eventName = dataCom[i][1]; // Nom en colonne B
          break;
        }
      }
    }

    // On écrit dans PROSPECTS (A à H)
    var sheetPros = ss.getSheetByName("PROSPECTS");
    if (!sheetPros) {
      sheetPros = ss.insertSheet("PROSPECTS");
      sheetPros.appendRow(["ID_Prospect", "Nom", "Prenom", "Email", "Telephone", "Source", "Commentaire", "ID_Evenement"]);
    }

    sheetPros.appendRow([
      "PR" + new Date().getTime(), // A: ID
      p.nom,                        // B: Nom
      p.prenom,                     // C: Prenom
      p.email,                      // D: Email
      p.tel,                        // E: Tel
      eventName,                    // F: Source (Nom de l'event)
      "Inscrit via formulaire",     // G: Commentaire
      p.eventId                     // H: ID de l'event (Lien pour le pointage)
    ]);

    return "SUCCESS";
  } catch (e) {
    throw new Error("Erreur lors de l'inscription : " + e.toString());
  }
}
function handleGetParticipants_(p, ss) {
  try {
    const sheetPros = ss.getSheetByName("PROSPECTS");
    if (!sheetPros) return createJsonResponse_({ success: true, data: [] });

    const dataPros = sheetPros.getDataRange().getValues();
    const sheetEtu = ss.getSheetByName("ETUDIANTS");
    const dataEtu = sheetEtu ? sheetEtu.getDataRange().getValues() : [];
    
    const participants = [];
    const eventIdCible = String(p.eventId).trim();

    // On parcourt l'onglet PROSPECTS (à partir de la ligne 2)
    for (let i = 1; i < dataPros.length; i++) {
      // COLONNE H (index 7) : C'est là qu'est stocké l'ID COM...
      const idEvtInscrit = String(dataPros[i][7] || "").trim();

      if (idEvtInscrit === eventIdCible) {
        const emailInscrit = String(dataPros[i][3] || "").toLowerCase().trim();
        
        // Vérification si c'est un étudiant connu (Rapprochement auto)
        let isEtudiant = false;
        for (let j = 1; j < dataEtu.length; j++) {
          if (String(dataEtu[j][4]).toLowerCase().trim() === emailInscrit) {
            isEtudiant = true;
            break;
          }
        }

        participants.push({
          id: dataPros[i][0],
          nom: dataPros[i][1],
          prenom: dataPros[i][2],
          email: emailInscrit,
          tel: dataPros[i][4],
          presence: dataPros[i][6] === "Présent" ? "Présent" : "Inscrit",
          isEtudiant: isEtudiant
        });
      }
    }

    return createJsonResponse_({ success: true, data: participants });
  } catch (e) {
    return createJsonResponse_({ success: false, message: e.toString() });
  }
}
function handleGetStudentsMinList_(ss) {
  // Mise en cache 20s : ETUDIANTS a de nombreux écrivains dispersés (comme stats_v1),
  // un TTL court suffit plutôt qu'une invalidation ciblée.
  return getCachedJsonResponse_('students_min_v2', 20, function() {
  const sheet = ss.getSheetByName("ETUDIANTS");
  const data = sheet.getDataRange().getValues();
  const list = [];
  for (let i = 1; i < data.length; i++) {
    const mail = String(data[i][4] || "").trim();
    if (mail && mail.includes('@')) {
      list.push({
        id:     String(data[i][0]  || ""),
        nom:    String(data[i][2]  || ""),   // col C
        prenom: String(data[i][3]  || ""),   // col D
        email:  mail,                          // col E
        classe: String(data[i][14] || "").trim(), // col O
        statut: String(data[i][13] || "").toLowerCase(), // col N
        typo:   String(data[i][20] || "").toLowerCase(),  // col U
        sortie: String(data[i][18] || "").trim(),  // col S — date de sortie (vide = toujours inscrit)
        id_ent:  String(data[i][11] || "").trim(), // col L — entreprise d'alternance
        id_cont: String(data[i][12] || "").trim()  // col M — maître d'apprentissage (id_contact)
      });
    }
  }
  list.sort((a, b) => a.nom.localeCompare(b.nom));
  return createJsonResponse_({ success: true, data: list });
  });
}

function handleGetEnterprisesMinList_(ss) {
  try {
    var sheet = getSheetSafe_(ss, "PARTENARIAT");
    var data = sheet.getDataRange().getValues();
    var seen = {};
    var result = [];
    for (var i = 1; i < data.length; i++) {
      var id = String(data[i][1] || "").trim();
      var nom = String(data[i][2] || "").trim();
      if (id && nom && !seen[id]) {
        seen[id] = true;
        result.push({ id: id, nom: nom });
      }
    }
    result.sort(function(a, b) { return a.nom.localeCompare(b.nom, 'fr'); });
    return createJsonResponse_({ success: true, data: result });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleAttachStudentToEnterprise_(p, ss) {
  try {
    var idEtu = String(p.idEtu || "").trim();
    var idEnt = String(p.idEntreprise || "").trim().toUpperCase();
    var nomEnt = String(p.nomEntreprise || "").trim();
    var type = String(p.type || "actif");

    var sheetEtu = getSheetSafe_(ss, "ETUDIANTS");
    var dataEtu = sheetEtu.getDataRange().getValues();
    var rowIdx = -1, nom = "", prenom = "", classe = "", campus = "";
    for (var i = 1; i < dataEtu.length; i++) {
      if (String(dataEtu[i][0]).trim() === idEtu) {
        rowIdx = i + 1;
        nom    = String(dataEtu[i][2] || "").trim();
        prenom = String(dataEtu[i][3] || "").trim();
        classe = String(dataEtu[i][14] || "").trim();
        campus = String(dataEtu[i][22] || "").trim();
        break;
      }
    }
    if (rowIdx === -1) return createJsonResponse_({ success: false, message: "Étudiant introuvable" });

    if (type === "actif") {
      sheetEtu.getRange(rowIdx, 12).setValue(idEnt);
      sheetEtu.getRange(rowIdx, 13).setValue("");
      sheetEtu.getRange(rowIdx, 22).setValue(nomEnt);
      var currentStatut = String(dataEtu[rowIdx - 1][13] || "").toLowerCase();
      if (!currentStatut.includes("altern") && !currentStatut.includes("apprenti")) {
        sheetEtu.getRange(rowIdx, 14).setValue("Alternant");
      }
      logAction_(p.idAuteur, p.roleAuteur, "Liaison manuelle", "Etudiant", idEtu, prenom + " " + nom + " → rattaché à " + nomEnt);
    } else {
      var ws = _getOrCreateAnciensSheet_(ss);
      var existing = ws.getDataRange().getValues();
      var doublon = existing.slice(1).some(function(r) {
        return String(r[1]).trim().toUpperCase() === idEnt && String(r[2]).trim() === idEtu && String(r[6]) !== "Erreur";
      });
      if (doublon) return createJsonResponse_({ success: false, message: "Un lien existe déjà pour cet étudiant et cette entreprise." });
      ws.appendRow(["ANC-" + Date.now(), idEnt, idEtu, nom, prenom, new Date(), "Confirmé", nomEnt, classe, campus, "Ajout manuel"]);
      logAction_(p.idAuteur, p.roleAuteur, "Liaison passée", "AncienAlternant", idEtu, prenom + " " + nom + " — ancienne entreprise « " + nomEnt + " » ajoutée");
    }
    return createJsonResponse_({ success: true });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handlePreviewComMail_(p, ss) {
  try {
    const wsEtu = getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues();
    let contactsList = [];

    let cnf = p.cible || {};
    if (typeof cnf === 'string') { try { cnf = JSON.parse(cnf); } catch(e) { cnf = {}; } }

    // --- CHEMIN SPÉCIAL ATELIERS (auto-ciblage) ---
    const typeEvt = String(p.type || "").trim();
    const isAtelier = typeEvt === "Atelier CV" || typeEvt === "Atelier LinkedIn" || typeEvt === "Atelier Mixte";
    if (isAtelier) {
      const isAtelierCVOnly  = typeEvt === "Atelier CV";
      const isAtelierLIOnly  = typeEvt === "Atelier LinkedIn";
      const isAtelierMixte   = typeEvt === "Atelier Mixte";
      const campusCible = String(p.campus || "").toLowerCase().trim();
      // Mapping noms du formulaire → valeurs réelles de la colonne W
      var CAMPUS_MAP = { "marseille": "hecg", "aix": "hecg_aix" };
      var campusCibleFeuille = CAMPUS_MAP[campusCible] || campusCible;
      const classesCiblesAtelier = Array.isArray(cnf.classesCibles) ? cnf.classesCibles : [];
      for (let i = 1; i < wsEtu.length; i++) {
        const row = wsEtu[i];
        const mail = String(row[4] || "").trim().toLowerCase();
        if (!mail.includes('@')) continue;
        const typo   = String(row[20] || "").toLowerCase();
        const statut = String(row[13] || "").toLowerCase();
        const faitCV = String(row[15] || "").toLowerCase().includes("oui");
        const faitLI = String(row[16] || "").toLowerCase().includes("oui");
        const campus = String(row[22] || "").toLowerCase();
        const classe = String(row[14] || "").trim();
        // Inscrit ou Préinscrit uniquement (pas sorti, pas prospect)
        if (!typo.includes("inscrit") || typo.includes("sorti")) continue;
        // En recherche (exclut alternance, initial, etc.)
        if (!statut.includes("recherche")) continue;
        // Filtre campus : correspondance exacte avec la valeur de la feuille
        if (campusCible && campus && campus !== campusCibleFeuille) continue;
        // Filtre par classe si une sélection partielle est précisée
        if (classesCiblesAtelier.length > 0 && !classesCiblesAtelier.includes(classe)) continue;
        // Déjà passé l'atelier ?
        if (isAtelierCVOnly && faitCV) continue;
        if (isAtelierLIOnly && faitLI) continue;
        if (isAtelierMixte && faitCV && faitLI) continue;
        contactsList.push({ email: mail, nom: (row[3] || "") + " " + (row[2] || ""), source: "Atelier", classe: classe });
      }
      // Emails ajoutés manuellement
      if (p.emailsLibres) {
        String(p.emailsLibres).split(',').forEach(function(raw) {
          const mail = raw.trim().toLowerCase();
          if (mail.includes('@')) contactsList.push({ email: mail, nom: mail, source: "Ajouté" });
        });
      }
      const unique = contactsList.filter(function(v, i, a) { return a.findIndex(function(t) { return t.email === v.email; }) === i; });
      return createJsonResponse_({ success: true, data: unique });
    }

    // 1-2. ÉTUDIANTS + ENTREPRISES : même moteur que l'envoi des campagnes (campagnes_filtres.gs),
    // avec les filtres avancés éventuels (p.filtres). Communication.html n'en envoie pas → inchangé.
    contactsList = _campCiblerContacts_(ss, cnf, p.filtres);

    // 3. EMAILS AJOUTÉS MANUELLEMENT (au cas par cas depuis le formulaire)
    if (p.emailsLibres) {
      String(p.emailsLibres).split(/[\s,;]+/).forEach(function(raw) {
        const mail = String(raw || "").trim().toLowerCase();
        if (mail.includes('@')) contactsList.push({ email: mail, nom: mail, source: "Ajouté" });
      });
    }

    // Suppression des doublons (la 1re occurrence gagne : un étudiant ciblé
    // prime sur le même email ressaisi manuellement)
    const unique = contactsList.filter((v, i, a) => a.findIndex(t => t.email === v.email) === i);
    return createJsonResponse_({ success: true, data: unique });

  } catch(e) {
    return createJsonResponse_({ success: false, message: "Erreur : " + e.toString() });
  }
}



function handleDeleteComEvent_(p, ss) {
  const ws = getSheetSafe_(ss, "CAMPAGNES_COM");
  const data = ws.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === p.id) {
      const nomEvt = data[i][1] || "?";
      const typeEvt = data[i][5] || "?";
      ws.getRange(i + 1, 8).setValue("Archivé");
      logAction_(p.idAuteur, p.roleAuteur, "Suppression", "Com & Événements", p.id, "Événement archivé : " + nomEvt + " (" + typeEvt + ")");
      _invalidateComEventsCache_();
      break;
    }
  }
  return createJsonResponse_({ success: true, message: "Événement rangé dans l'historique." });
}


function sendWeeklyReminders() {
  const ss = SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ");
  const wsCom = ss.getSheetByName("CAMPAGNES_COM");
  const dataCom = wsCom.getDataRange().getValues();
  
  // 1. On cherche la configuration "Relance Hebdo"
  let config = dataCom.find(row => row[0] === "RELANCE_HEBDO");
  if (!config || config[7] !== "Actif") return; // On ne fait rien si elle n'est pas "Actif"

  const subject = config[3]; // L'objet que vous avez modifié dans l'appli
  const hook = config[4];    // L'accroche / texte (si besoin)

  // 2. Récupération des offres de l'onglet OFFRES
  const wsOffres = ss.getSheetByName("OFFRES");
  const offres = wsOffres.getDataRange().getValues();
  let offresHtml = "<div style='font-family: Arial; line-height: 1.6;'>";
  
  for(let j=1; j < offres.length; j++) {
    // On ne prend que les offres "Reçue" (Col J = index 9)
    if(String(offres[j][9]).includes("Reçue")) {
       offresHtml += `
         <div style="margin-bottom: 15px; padding: 10px; border-left: 4px solid #F26522; background: #f9f9f9;">
           <b style="color: #1A4E8A;">${offres[j][14]}</b> chez <i>${offres[j][4]}</i><br>
           <a href="${offres[j][1]}" style="color: #F26522; font-weight: bold; text-decoration: none;">Voir l'offre →</a>
         </div>`;
    }
  }
  offresHtml += "</div>";

  // 3. Envoi aux étudiants ciblés (En recherche + Inscrits/Prein)
  const wsEtu = ss.getSheetByName("ETUDIANTS");
  const etuData = wsEtu.getDataRange().getValues();

  etuData.forEach((row, i) => {
    if (i === 0) return;
    let mail = String(row[4]).trim();
    let prenom = row[3];
    let statut = String(row[13]).toLowerCase();
    let typo = String(row[20]).toLowerCase();

    if (statut.includes("recherche") && typo.includes("inscrit")) {
      let body = `<h3>Bonjour ${prenom},</h3>
                  <p>La recherche d'alternance demande de la persévérance. Voici les dernières opportunités partagées cette semaine :</p>
                  ${offresHtml}
                  <p>N'oublie pas de relancer les entreprises après 5 jours !<br><b>L'équipe HECG</b></p>`;
      
      GmailApp.sendEmail(mail, subject, "", { htmlBody: body });
    }
  });

  // Mise à jour de la date de "Dernier Envoi" (Col G)
  for(let k=1; k<dataCom.length; k++) {
    if(dataCom[k][0] === "RELANCE_HEBDO") {
      wsCom.getRange(k+1, 7).setValue(new Date());
      break;
    }
  }
}

function processWeeklyCampagnes() {
  const ss = SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ");
  const sheetCamp = ss.getSheetByName("CAMPAGNES"); // Onglet lié à campagnes.html
  const dataCamp = sheetCamp.getDataRange().getValues();
  
  // 1. Trouver la campagne active hebdomadaire
  const camp = dataCamp.find(r => r[2] === "Hebdomadaire" && r[8] === "Active");
  if (!camp) return;

  const subjectTemplate = camp[6]; // Colonne Objet
  const bodyTemplate = camp[7];    // Colonne Message/Corps

  // 2. Préparer la liste des offres (depuis l'onglet OFFRES)
  const offres = ss.getSheetByName("OFFRES").getDataRange().getValues();
  let htmlOffres = "<ul style='color: #1A4E8A; font-weight: bold;'>";
  offres.slice(1).forEach(o => {
    if(o[9] === "Reçue") { // Filtrage des offres actives
      htmlOffres += `<li>${o[14]} chez ${o[4]} - <a href='${o[1]}'>Postuler</a></li>`;
    }
  });
  htmlOffres += "</ul>";

  // 3. Envoyer à chaque étudiant ciblé
  const etudiants = ss.getSheetByName("ETUDIANTS").getDataRange().getValues();
  etudiants.slice(1).forEach(etu => {
    const statut = String(etu[13]).toLowerCase();
    const typo = String(etu[20]).toLowerCase();
    
    // Filtre : Recherche + (Inscrit ou Préinscrit)
    if (statut.includes("recherche") && typo.includes("inscrit")) {
      const email = etu[4];
      const prenom = etu[3];

      // Remplacement des variables dynamiques
      const finalSubject = subjectTemplate.replace("{{PRENOM}}", prenom);
      const finalBody = bodyTemplate
        .replace("{{PRENOM}}", prenom)
        .replace("{{LISTE_OFFRES}}", htmlOffres);

      GmailApp.sendEmail(email, finalSubject, "", { htmlBody: finalBody });
    }
  });
}

// Créer une campagne — écrit dans le schéma CAMP_COL
// A ID | B Nom | C Objet | D Corps | E Cible | F Fréquence | G DernierEnvoi | H Statut | I PJ_URL | J EmailsManuels | K EmailsExclus
function handleCreateCampaign_(p, ss) {
  try {
    const sheet = getSheetSafe_(ss, "CAMPAGNES");
    const newId = "CMP-" + Math.floor(10000 + Math.random() * 90000);
    // Le front envoie la clé "cible" (tableau) ; on tolère aussi l'ancienne "cibles".
    const ciblesCampagne = p.cible || p.cibles || "";
    const cibleStr = Array.isArray(ciblesCampagne) ? ciblesCampagne.join(", ") : String(ciblesCampagne);
    const emailsManuelsStr = String(p.emailsManuels || "");
    const emailsExclusStr = Array.isArray(p.emailsExclus) ? p.emailsExclus.join(", ") : String(p.emailsExclus || "");
    // Le formulaire campagnes.html envoie la clé "corps" ; on tolère aussi "message".
    const messageCampagne = (p.corps !== undefined && p.corps !== "") ? p.corps : (p.message || p.corps || "");
    if (!String(messageCampagne).trim()) {
      return createJsonResponse_({ success: false, message: "Le message de la campagne est vide." });
    }
    if (String(messageCampagne).length > 48000) {
      return createJsonResponse_({ success: false, message: "Message trop long pour être enregistré (max ~48 000 caractères). Allégez le HTML ou hébergez les images ailleurs." });
    }
    const newRow = [];
    newRow[CAMP_COL.ID]      = newId;
    newRow[CAMP_COL.NOM]     = p.nom || "Sans nom";
    newRow[CAMP_COL.OBJET]   = p.objet || "Sans objet";
    newRow[CAMP_COL.CORPS]   = messageCampagne;
    newRow[CAMP_COL.CIBLE]   = cibleStr;
    newRow[CAMP_COL.FREQ]    = p.frequence || "Une fois";
    newRow[CAMP_COL.DERNIER] = "";
    newRow[CAMP_COL.STATUT]  = "À lancer";
    newRow[CAMP_COL.PJ]      = String(p.pjUrl || "");
    newRow[CAMP_COL.MANUELS] = emailsManuelsStr;
    newRow[CAMP_COL.EXCLUS]  = emailsExclusStr;
    newRow[CAMP_COL.FILTRES] = _campFiltresJson_(p.filtres);
    for (var k = 0; k < newRow.length; k++) if (newRow[k] === undefined) newRow[k] = "";
    _campEnteteFiltres_(sheet);
    sheet.appendRow(newRow);
    _invalidateCampagnesCache_();
    try {
      var resumeF = _campFiltresResume_(p.filtres);
      logAction_(p.idAuteur, p.roleAuteur, "Création", "Campagnes — ciblage", newId,
        "Campagne « " + (p.nom || "Sans nom") + " » créée — cibles : " + (cibleStr || "aucune") + (resumeF ? " · filtres : " + resumeF : ""));
    } catch (eL) {}
    return createJsonResponse_({ success: true, message: "Campagne créée !", id: newId });
  } catch (e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// Mettre à jour (Modifier) — fusion : ne réécrit QUE les champs réellement fournis
// (l'ancienne version écrasait objet/message/cible avec "undefined" quand la modale
// d'édition n'envoyait que nom / fréquence / statut).
function handleUpdateCampaign_(p, ss) {
  try {
    const sheet = getSheetSafe_(ss, "CAMPAGNES");
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][CAMP_COL.ID]) === String(p.id)) {
        const row = data[i].slice();
        while (row.length <= CAMP_COL.FILTRES) row.push("");
        if (p.nom       !== undefined) row[CAMP_COL.NOM]   = p.nom;
        if (p.frequence !== undefined) row[CAMP_COL.FREQ]  = p.frequence;
        if (p.objet     !== undefined) row[CAMP_COL.OBJET] = p.objet;
        var nouveauMessage = (p.message !== undefined) ? p.message : (p.corps !== undefined ? p.corps : undefined);
        if (nouveauMessage !== undefined) {
          if (String(nouveauMessage).length > 48000) {
            return createJsonResponse_({ success: false, message: "Message trop long pour être enregistré (max ~48 000 caractères). Allégez le HTML ou hébergez les images ailleurs." });
          }
          row[CAMP_COL.CORPS] = nouveauMessage;
        }
        if (p.statut    !== undefined) row[CAMP_COL.STATUT] = p.statut;
        if (p.cible !== undefined || p.cibles !== undefined) {
          const cb = (p.cible !== undefined) ? p.cible : p.cibles;
          row[CAMP_COL.CIBLE] = Array.isArray(cb) ? cb.join(", ") : String(cb || "");
        }
        if (p.emailsManuels !== undefined) row[CAMP_COL.MANUELS] = String(p.emailsManuels || "");
        if (p.emailsExclus  !== undefined) row[CAMP_COL.EXCLUS]  = Array.isArray(p.emailsExclus) ? p.emailsExclus.join(", ") : String(p.emailsExclus || "");
        if (p.pjUrl         !== undefined) row[CAMP_COL.PJ]      = String(p.pjUrl || "");
        if (p.filtres       !== undefined) {
          row[CAMP_COL.FILTRES] = _campFiltresJson_(p.filtres);
          _campEnteteFiltres_(sheet);
          try {
            var resumeU = _campFiltresResume_(p.filtres);
            logAction_(p.idAuteur, p.roleAuteur, "Modification", "Campagnes — ciblage", String(p.id),
              "Campagne « " + row[CAMP_COL.NOM] + " » modifiée — cibles : " + (row[CAMP_COL.CIBLE] || "aucune") + " · filtres : " + (resumeU || "aucun"));
          } catch (eL) {}
        }
        for (var k = 0; k < row.length; k++) if (row[k] === undefined) row[k] = "";
        if (sheet.getMaxColumns() < row.length) sheet.insertColumnsAfter(sheet.getMaxColumns(), row.length - sheet.getMaxColumns());
        sheet.getRange(i + 1, 1, 1, row.length).setValues([row]);
        break;
      }
    }
    _invalidateCampagnesCache_();
    return createJsonResponse_({ success: true, message: "Campagne mise à jour !" });
  } catch (e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// ══════════════════════════════════════════════════════════════════
//  MOTEUR D'ENVOI DES CAMPAGNES — schéma CAMP_COL
//  A ID | B Nom | C Objet | D Corps | E Cible | F Fréquence | G DernierEnvoi
//   | H Statut | I PJ_URL | J EmailsManuels | K EmailsExclus
// ══════════════════════════════════════════════════════════════════

// Convertit la chaîne "cible" stockée (jetons cochés dans campagnes.html)
// en objet compris par la logique de filtrage.
function _campagneCibleToCnf_(cibleStr) {
  var cnf = {};
  String(cibleStr || "").split(/[\s,;]+/).forEach(function(tok) {
    switch (String(tok).trim().toLowerCase()) {
      case "recherche":  cnf.target_recherche = true; break;
      case "prein":
      case "preinscrit":
      case "préinscrit": cnf.b2c_preinscrits = true; break;
      case "prospect":   cnf.b2c_prospects  = true; break;
      case "inscrit":    cnf.b2c_inscrits   = true; break;
      case "ent_avec":   cnf.b2b_avec       = true; break;
      case "ent_sans":   cnf.b2b_sans       = true; break;
      case "sortis":     cnf.b2c_sortis     = true; break;
    }
  });
  return cnf;
}

// Liste finale : cibles prédéfinies + emails manuels − emails exclus. → [{email, nom, prenom}]
function _resolveCampagneRecipients_(ss, cibleStr, emailsManuels, emailsExclus, filtres) {
  var cnf = _campagneCibleToCnf_(cibleStr);
  var out = [], seen = {};
  function add(email, nom, prenom) {
    var e = String(email || "").trim().toLowerCase();
    if (e.indexOf('@') === -1 || seen[e]) return;
    seen[e] = true;
    out.push({ email: e, nom: String(nom || e).trim(), prenom: String(prenom || "").trim() });
  }

  // Même moteur que l'aperçu (campagnes_filtres.gs) : cibles cochées + filtres avancés
  _campCiblerContacts_(ss, cnf, filtres).forEach(function(c) { add(c.email, c.nom, c.prenom); });

  String(emailsManuels || "").split(/[\s,;]+/).forEach(function(raw) { add(raw, raw, ""); });

  var exclus = {};
  String(emailsExclus || "").split(/[\s,;]+/).forEach(function(raw) {
    var e = String(raw || "").trim().toLowerCase();
    if (e) exclus[e] = true;
  });
  return out.filter(function(c) { return !exclus[c.email]; });
}

// Envoi effectif. overrideRecipients = liste imposée (mode test). Renvoie {sent, errors, recipients}.
function _envoyerCampagne_(ss, camp, overrideRecipients) {
  var nom   = String(camp[CAMP_COL.NOM] || "Campagne");
  var objet = String(camp[CAMP_COL.OBJET] || "").trim() || "Message HECG";
  var corps = String(camp[CAMP_COL.CORPS] || "").trim();
  if (!corps) throw new Error("Le message de cette campagne est vide (colonne D « Corps » de l'onglet CAMPAGNES). Ouvrez-la avec ✏️, saisissez le texte de l'email et enregistrez, puis relancez.");

  var recipients = overrideRecipients || _resolveCampagneRecipients_(
    ss, String(camp[CAMP_COL.CIBLE] || ""), String(camp[CAMP_COL.MANUELS] || ""), String(camp[CAMP_COL.EXCLUS] || ""),
    camp[CAMP_COL.FILTRES]
  );
  if (!recipients.length) return { sent: 0, errors: 0, recipients: [], reason: "Aucun destinataire pour cette campagne." };

  var attachments = [];
  var pjUrl = String(camp[CAMP_COL.PJ] || "");
  if (pjUrl) {
    try { var m = pjUrl.match(/[-\w]{25,}/); if (m) attachments = [DriveApp.getFileById(m[0]).getBlob()]; } catch (e) {}
  }

  var signature = getSignatureHTML();
  var sent = 0, errors = 0, quotaStop = false;
  var quota = 999999;
  try { quota = MailApp.getRemainingDailyQuota(); } catch (eQ) {}

  recipients.forEach(function(r) {
    if (quotaStop) return;
    if (sent >= quota) { quotaStop = true; return; }
    try {
      var prenom = r.prenom || (r.nom ? String(r.nom).split(" ")[0] : "");
      var sujet = objet.replace(/\{\{\s*PRENOM\s*\}\}/gi, prenom);
      var html = corps.replace(/\{\{\s*PRENOM\s*\}\}/gi, prenom);
      if (html.indexOf("<") === -1) html = html.replace(/\n/g, "<br>"); // message en texte simple → HTML
      // Signature insérée avant </body> si le message est un document HTML complet.
      var htmlFinal = /<\/body>/i.test(html) ? html.replace(/<\/body>/i, signature + "</body>") : (html + signature);
      var opts = { htmlBody: htmlFinal, name: "HECG - École de Gestion" };
      if (attachments.length) opts.attachments = attachments;
      GmailApp.sendEmail(r.email, sujet, "", opts);
      sent++;
    } catch (eSend) { errors++; }
  });

  try {
    logMailDetail_(SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ"), {
      auteur: "CRM — Campagnes", categorie: "Campagne", sousCat: "Envoi — " + nom,
      objet: objet, destinataires: recipients.map(function(r) { return r.email; }),
      corps: corps, sourceId: String(camp[0] || "")
    });
  } catch (eLog) {}

  return { sent: sent, errors: errors, recipients: recipients, quotaStop: quotaStop };
}

// Fonction pour lancer manuellement la campagne depuis le bouton 🚀
function handleRunCampagneManual_(p, ss) {
  try {
    var sheet = getSheetSafe_(ss, "CAMPAGNES");
    var data = sheet.getDataRange().getValues();
    var campId = String(p.id || p.campaignId || "").trim();
    var rowIdx = -1;
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === campId) { rowIdx = i; break; }
    }
    if (rowIdx === -1) return createJsonResponse_({ success: false, message: "Campagne introuvable." });

    var camp = data[rowIdx];
    var res = _envoyerCampagne_(ss, camp);
    if (!res.recipients.length) return createJsonResponse_({ success: false, message: res.reason || "Aucun destinataire." });

    var freq = String(camp[CAMP_COL.FREQ] || "Une fois");
    sheet.getRange(rowIdx + 1, CAMP_COL.DERNIER + 1).setValue(new Date());                            // G : dernier envoi
    sheet.getRange(rowIdx + 1, CAMP_COL.STATUT + 1).setValue(freq === "Une fois" ? "Terminée" : "Active"); // H : statut
    _invalidateCampagnesCache_();
    logAction_(p.idAuteur, p.roleAuteur, "Envoi", "Campagnes", campId,
      "Campagne « " + camp[CAMP_COL.NOM] + " » lancée — " + res.sent + " envoi(s)" + (res.errors ? ", " + res.errors + " échec(s)" : "")
      + (_campFiltresResume_(camp[CAMP_COL.FILTRES]) ? " · filtres : " + _campFiltresResume_(camp[CAMP_COL.FILTRES]) : ""));

    return createJsonResponse_({
      success: true,
      count: res.sent,
      message: res.sent + " email(s) envoyé(s)"
        + (res.errors ? " · " + res.errors + " échec(s)" : "")
        + (res.quotaStop ? " · quota d'envoi Gmail atteint, le reste partira demain" : "")
    });
  } catch (e) {
    return createJsonResponse_({ success: false, message: e.toString() });
  }
}

// Fonction pour envoyer un test (à l'adresse de l'utilisateur connecté par défaut)
function handleTestCampaign_(p, ss) {
  try {
    var sheet = getSheetSafe_(ss, "CAMPAGNES");
    var data = sheet.getDataRange().getValues();
    var campId = String(p.campaignId || p.id || "").trim();
    var camp = null;
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === campId) { camp = data[i]; break; }
    }
    if (!camp) throw new Error("Campagne introuvable.");

    var settings = JSON.parse(handleGetSettings_(ss).getContent());
    var dest = String(p.testEmail || p.emailAuteur || settings.email_test || SENDER_EMAIL).trim();

    var campTest = camp.slice();
    campTest[CAMP_COL.OBJET] = "[TEST] " + String(camp[CAMP_COL.OBJET] || "");
    var res = _envoyerCampagne_(ss, campTest, [{ email: dest, nom: dest, prenom: "" }]);

    return createJsonResponse_({
      success: res.sent > 0,
      message: res.sent > 0 ? ("Email de test envoyé à " + dest) : "Échec de l'envoi du test."
    });
  } catch (e) {
    return createJsonResponse_({ success: false, message: e.toString() });
  }
}

// Fonction pour dupliquer une campagne existante
function handleDuplicateCampaign_(p, ss) {
  try {
    const sheet = getSheetSafe_(ss, "CAMPAGNES");
    const data = sheet.getDataRange().getValues();
    const original = data.find(r => String(r[0]) === String(p.campaignId));
    
    if (!original) throw new Error("Original introuvable.");

    const newId = "CMP-" + Math.floor(10000 + Math.random() * 90000);
    const newRow = [...original];
    newRow[CAMP_COL.ID]      = newId;
    newRow[CAMP_COL.NOM]     = original[CAMP_COL.NOM] + " (Copie)";
    newRow[CAMP_COL.DERNIER] = "";
    newRow[CAMP_COL.STATUT]  = "À lancer";

    sheet.appendRow(newRow);
    _invalidateCampagnesCache_();
    return createJsonResponse_({ success: true, message: "Campagne dupliquée !" });
  } catch (e) {
    return createJsonResponse_({ success: false, message: e.toString() });
  }
}

function runScheduledCampaigns() {
  const ss = SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ");
  const sheetCamp = getSheetSafe_(ss, "CAMPAGNES");
  const dataCamp = sheetCamp.getDataRange().getValues();

  // Normalisation à minuit pour éviter les décalages d'heure dus au trigger
  const today = new Date();
  today.setHours(0, 0, 0, 0);

  let nbLancees = 0;
  let nbIgnorees = 0;
  let nbErreurs = 0;
  const erreurDetails = [];

  for (let i = 1; i < dataCamp.length; i++) {
    const row = dataCamp[i];
    const idCmp = row[CAMP_COL.ID];
    const freq = row[CAMP_COL.FREQ];
    const statut = row[CAMP_COL.STATUT];

    if (statut !== "Active") { nbIgnorees++; continue; }

    let dernierEnvoi = null;
    if (row[CAMP_COL.DERNIER]) {
      dernierEnvoi = new Date(row[CAMP_COL.DERNIER]);
      dernierEnvoi.setHours(0, 0, 0, 0); // Normalisation identique
    }

    let doitPartir = false;

    // SÉCURITÉ : le CRON ne fait QUE reconduire une campagne récurrente déjà
    // lancée manuellement au moins une fois (dernierEnvoi rempli). Il ne lance
    // jamais une campagne "de zéro" — ça, c'est le bouton 🚀 dans l'appli.
    if (dernierEnvoi && freq !== "Une fois") {
      const joursEcoules = Math.floor((today - dernierEnvoi) / (1000 * 60 * 60 * 24));
      if (freq === "Hebdomadaire" && joursEcoules >= 7)  doitPartir = true;
      else if (freq === "Mensuelle" && joursEcoules >= 28) doitPartir = true;
      else if (freq === "Compte à rebours" && joursEcoules >= 1) doitPartir = true;
    }

    if (doitPartir) {
      try {
        Logger.log("Lancement de la campagne : " + row[CAMP_COL.NOM]);
        _envoyerCampagne_(ss, row);
        sheetCamp.getRange(i + 1, CAMP_COL.DERNIER + 1).setValue(new Date());
        if (freq === "Une fois") sheetCamp.getRange(i + 1, CAMP_COL.STATUT + 1).setValue("Terminée");
        nbLancees++;
      } catch (e) {
        nbErreurs++;
        erreurDetails.push("Campagne [" + idCmp + "] : " + e.toString());
      }
    } else {
      nbIgnorees++;
    }
  }

  logExecutionAuto_(ss, "runScheduledCampaigns", nbLancees, nbIgnorees, nbErreurs, erreurDetails.join(" | "));
}
// ==========================================
// MOTEUR DES ALERTES PARTENAIRES
// ==========================================

// 1. Lire et afficher les alertes actives
// Invalide le cache de handleGetAllAlerts_ après toute écriture sur ALERTES_PARTENAIRES.
function _invalidatePartnerAlertsCache_() {
  try { CacheService.getScriptCache().remove('alerts_partners_v1'); } catch(e) {}
}

function handleGetAllAlerts_(p, ss) {
  // Mise en cache 20s : évite de relire ALERTES_PARTENAIRES + PARTENARIAT à chaque ouverture.
  return getCachedJsonResponse_('alerts_partners_v1', 20, function() {
  try {
    const sA = getSheetSafe_(ss, "ALERTES_PARTENAIRES");
    const sP = getSheetSafe_(ss, "PARTENARIAT");
    const dA = sA.getDataRange().getValues();
    const dP = sP.getDataRange().getValues();

    // Dictionnaire pour trouver le nom de l'entreprise via son ID (Sécurisé majuscules/espaces)
    const partMap = {};
    for(let j = 1; j < dP.length; j++) {
      // On associe l'ID (Col B) au NOM (Col C) en ignorant les espaces/majuscules
      let cleanId = String(dP[j][1] || "").trim().toUpperCase();
      if(cleanId) partMap[cleanId] = String(dP[j][2] || "Entreprise sans nom").trim();
    }

    const list = [];
    for(let i = 1; i < dA.length; i++) {
      // On ignore les lignes vides, terminées ou annulées
      if(!dA[i][0] || dA[i][5] === "Terminé" || dA[i][5] === "Annulé") continue;

      let dateObj = new Date(dA[i][2]);
      let idAlerte = String(dA[i][1]).trim().toUpperCase();
      let nomTrouve = partMap[idAlerte] ? partMap[idAlerte] : ("ID : " + dA[i][1]);

      list.push({
        id: dA[i][0],
        partId: dA[i][1],
        nomPartenaire: nomTrouve,
        dateRaw: dateObj.toISOString(),
        date: dateObj.toLocaleDateString('fr-FR'),
        msg: dA[i][3],
        freq: dA[i][4],
        destinataire: dA[i][6] || "",
        auteur: dA[i][7] || ""
      });
    }

    // On trie pour avoir les plus urgentes en premier
    list.sort((a, b) => new Date(a.dateRaw) - new Date(b.dateRaw));

    return createJsonResponse_({ success: true, data: list });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
  });
}

// 1b. Historique complet de toutes les alertes (y compris Terminé/Annulé)
function handleGetAlertsHistory_(p, ss) {
  try {
    const list = [];

    // --- ALERTES PARTENAIRES ---
    const sA = ss.getSheetByName("ALERTES_PARTENAIRES");
    if (sA) {
      const dA = sA.getDataRange().getValues();
      const sP = ss.getSheetByName("Partenariat") || ss.getSheetByName("PARTENARIAT");
      const partMap = {};
      if (sP) {
        const dP = sP.getDataRange().getValues();
        for (let j = 1; j < dP.length; j++) {
          const cleanId = String(dP[j][1] || "").trim().toUpperCase();
          if (cleanId) partMap[cleanId] = String(dP[j][2] || "Entreprise sans nom").trim();
        }
      }
      for (let i = 1; i < dA.length; i++) {
        if (!dA[i][0]) continue;
        const dateObj = new Date(dA[i][2]);
        const idAlerte = String(dA[i][1]).trim().toUpperCase();
        const nomTrouve = partMap[idAlerte] || ("ID : " + dA[i][1]);
        list.push({
          id: dA[i][0], type: "Partenaire",
          sujetId: dA[i][1], sujetNom: nomTrouve,
          partId: dA[i][1], nomPartenaire: nomTrouve,
          dateRaw: dateObj.toISOString(), date: dateObj.toLocaleDateString('fr-FR'),
          msg: dA[i][3], freq: dA[i][4],
          statut: dA[i][5] || "À faire",
          auteur: dA[i][7] || ""
        });
      }
    }

    // --- ALERTES ÉTUDIANTS ---
    const sE = ss.getSheetByName("ALERTES_ETUDIANTS");
    if (sE) {
      const dAE = sE.getDataRange().getValues();
      const dEtu = getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues();
      const etuMap = {};
      for (let j = 1; j < dEtu.length; j++) {
        const eid = String(dEtu[j][0] || "").trim();
        if (eid) etuMap[eid] = (String(dEtu[j][3] || "") + " " + String(dEtu[j][2] || "")).trim();
      }
      for (let i = 1; i < dAE.length; i++) {
        if (!dAE[i][0]) continue;
        const dateObj = new Date(dAE[i][2]);
        const idEtu = String(dAE[i][1] || "").trim();
        const nomEtu = etuMap[idEtu] || ("ID : " + idEtu);
        list.push({
          id: dAE[i][0], type: "Étudiant",
          sujetId: idEtu, sujetNom: nomEtu,
          partId: idEtu, nomPartenaire: nomEtu,
          dateRaw: dateObj.toISOString(), date: dateObj.toLocaleDateString('fr-FR'),
          msg: dAE[i][3], freq: dAE[i][4],
          statut: dAE[i][5] || "À faire",
          auteur: dAE[i][7] || ""
        });
      }
    }

    list.sort((a, b) => new Date(b.dateRaw) - new Date(a.dateRaw));
    return createJsonResponse_({ success: true, data: list });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// 2. Marquer comme Terminé (ou relancer si récurrent)
function handleCompleteAlert_(p, ss) {
  try {
    const sA = getSheetSafe_(ss, "ALERTES_PARTENAIRES");
    const dA = sA.getDataRange().getValues();

    for(let i = 1; i < dA.length; i++) {
      if(String(dA[i][0]) === p.id) {
        const idPart = String(dA[i][1]);
        const msgAlerte = String(dA[i][3] || "").substring(0, 60);
        if(dA[i][4] === "Unique") {
          sA.getRange(i+1, 6).setValue("Terminé");
          logAction_(p.idAuteur, p.roleAuteur, "Action", "Alertes Partenaires", idPart, "Alerte marquée Terminée : « " + msgAlerte + " »");
        } else {
          let oldDate = new Date(dA[i][2]);
          if(dA[i][4] === "Hebdomadaire") oldDate.setDate(oldDate.getDate() + 7);
          if(dA[i][4] === "Mensuelle") oldDate.setMonth(oldDate.getMonth() + 1);
          if(dA[i][4] === "Trimestrielle") oldDate.setMonth(oldDate.getMonth() + 3);
          sA.getRange(i+1, 3).setValue(oldDate);
          logAction_(p.idAuteur, p.roleAuteur, "Action", "Alertes Partenaires", idPart, "Alerte récurrente complétée, prochaine: " + oldDate.toLocaleDateString('fr-FR') + " : « " + msgAlerte + " »");
        }
        notifierMMOKEtCreerMission_(ss, p, "Partenaire", idPart, "cloture", msgAlerte);
        _invalidatePartnerAlertsCache_();
        return createJsonResponse_({ success: true });
      }
    }
    return createJsonResponse_({ success: false, message: "Alerte non trouvée" });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// 3. Modifier l'alerte
function handleUpdateAlert_(p, ss) {
  try {
    const sA = getSheetSafe_(ss, "ALERTES_PARTENAIRES");
    const dA = sA.getDataRange().getValues();

    for(let i = 1; i < dA.length; i++) {
      if(String(dA[i][0]) === p.id) {
        const idPart = String(dA[i][1]);
        sA.getRange(i+1, 3).setValue(p.date);
        sA.getRange(i+1, 4).setValue(p.msg);
        sA.getRange(i+1, 5).setValue(p.freq);
        sA.getRange(i+1, 7).setValue(p.destinataire);
        const newDate = p.date ? new Date(p.date).toLocaleDateString('fr-FR') : "?";
        logAction_(p.idAuteur, p.roleAuteur, "Modification", "Alertes Partenaires", idPart, "Alerte modifiée → Date: " + newDate + " | « " + String(p.msg || "").substring(0, 60) + " »");
        _invalidatePartnerAlertsCache_();
        return createJsonResponse_({ success: true, message: "Alerte mise à jour avec succès !" });
      }
    }
    return createJsonResponse_({ success: false });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// 4. Annuler l'alerte
function handleCancelAlert_(p, ss) {
  try {
    const sA = getSheetSafe_(ss, "ALERTES_PARTENAIRES");
    const dA = sA.getDataRange().getValues();

    for(let i = 1; i < dA.length; i++) {
      if(String(dA[i][0]) === p.id) {
        const idPart = String(dA[i][1]);
        const msgAlerte = String(dA[i][3] || "").substring(0, 60);
        sA.getRange(i+1, 6).setValue("Annulé");
        logAction_(p.idAuteur, p.roleAuteur, "Action", "Alertes Partenaires", idPart, "Alerte annulée : « " + msgAlerte + " »");
        _invalidatePartnerAlertsCache_();
        return createJsonResponse_({ success: true, message: "Alerte annulée" });
      }
    }
    return createJsonResponse_({ success: false });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// 5. Tester l'alerte (Envoi du Mail)
function handleTestAlert_(p, ss) {
  try {
    const sA = getSheetSafe_(ss, "ALERTES_PARTENAIRES");
    const sP = getSheetSafe_(ss, "PARTENARIAT");
    const dA = sA.getDataRange().getValues();
    
    let alertRow = dA.find(r => String(r[0]) === String(p.id));
    if(!alertRow) throw new Error("Alerte introuvable");
    
    const dP = sP.getDataRange().getValues();
    const pRow = dP.find(r => String(r[1]).trim().toUpperCase() === String(alertRow[1]).trim().toUpperCase());
    let partName = pRow ? String(pRow[2]).trim() : ("ID : " + alertRow[1]);

    const mailDest = alertRow[6] ? String(alertRow[6]).trim() : "m.mokhtari@hecg.fr";
    const subject = "[TEST ALERTE CRM] À contacter : " + partName;
    const body = `<div style="font-family: Arial, sans-serif; padding: 20px; border: 1px solid #eee; border-radius: 10px;">
                    <h2 style="color: #1A4E8A;"> Alerte HECG</h2>
                    <p><b> Entreprise concernée :</b> ${partName}</p>
                    <p><b> Date prévue :</b> ${new Date(alertRow[2]).toLocaleDateString('fr-FR')}</p>
                    <p><b> Fréquence :</b> ${alertRow[4]}</p>
                    <hr style="border: none; border-top: 1px solid #ddd; margin: 20px 0;">
                    <p><b> Votre note / message :</b></p>
                    <div style="background: #f9f9f9; padding: 15px; border-left: 4px solid #F26522; border-radius: 5px;">
                      ${String(alertRow[3]).replace(/\n/g, '<br>')}
                    </div>
                  </div>`;
    
    GmailApp.sendEmail(mailDest, subject, "", { htmlBody: body });
    return createJsonResponse_({ success: true, message: "Un email de test a été envoyé à " + mailDest });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// ==========================================
// ENVOI AUTOMATIQUE DES ALERTES PARTENAIRES (trigger quotidien)
// ==========================================
function envoyerAlertesPartenaires() {
  try {
    const ss = SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ");
    const sA = getSheetSafe_(ss, "ALERTES_PARTENAIRES");
    const sP = getSheetSafe_(ss, "PARTENARIAT");
    const dA = sA.getDataRange().getValues();
    const dP = sP.getDataRange().getValues();

    const today = new Date(); today.setHours(0, 0, 0, 0);

    const partMap = {};
    for (let j = 1; j < dP.length; j++) {
      const cleanId = String(dP[j][1] || "").trim().toUpperCase();
      if (cleanId) partMap[cleanId] = String(dP[j][2] || "Entreprise").trim();
    }

    let nbEnvoyes = 0, nbIgnores = 0, erreurs = "";

    for (let i = 1; i < dA.length; i++) {
      if (!dA[i][0]) continue;
      if (dA[i][5] === "Terminé" || dA[i][5] === "Annulé") { nbIgnores++; continue; }

      const dateAlerte = new Date(dA[i][2]); dateAlerte.setHours(0, 0, 0, 0);
      if (dateAlerte > today) { nbIgnores++; continue; }

      const mailDest = dA[i][6] ? String(dA[i][6]).trim() : "m.mokhtari@hecg.fr";
      if (!mailDest.includes("@")) { nbIgnores++; continue; }

      const partName = partMap[String(dA[i][1]).trim().toUpperCase()] || ("ID : " + dA[i][1]);
      const isRetard = dateAlerte < today;
      const subject = (isRetard ? "[⚠️ RETARD] " : "[🔔 ALERTE] ") + "À contacter : " + partName;
      const body = `<div style="font-family:Arial,sans-serif;padding:20px;border:1px solid #eee;border-radius:10px;">
        <h2 style="color:#1A4E8A;">🔔 Alerte CRM HECG</h2>
        ${isRetard ? '<p style="color:#dc2626;font-weight:bold;">⚠️ Cette alerte était prévue le ' + new Date(dA[i][2]).toLocaleDateString('fr-FR') + ' et n\'a pas encore été traitée.</p>' : ''}
        <p><b>Entreprise :</b> ${partName}</p>
        <p><b>Date prévue :</b> ${new Date(dA[i][2]).toLocaleDateString('fr-FR')} &nbsp;|&nbsp; <b>Fréquence :</b> ${dA[i][4]}</p>
        <hr style="border:none;border-top:1px solid #ddd;margin:15px 0;">
        <p><b>Note / message :</b></p>
        <div style="background:#f9f9f9;padding:15px;border-left:4px solid #F26522;border-radius:5px;">${String(dA[i][3]).replace(/\n/g,'<br>')}</div>
      </div>`;

      try {
        GmailApp.sendEmail(mailDest, subject, "", { htmlBody: body });
        nbEnvoyes++;
        try { logMailDetail_(ss, { auteur: "Système (CRON)", categorie: "Alerte", sousCat: "Alerte partenaire — " + (dA[i][4] || "Unique"), objet: subject, destinataires: [mailDest], corps: body, sourceId: String(dA[i][0] || "") }); } catch(eLog) {}
        if (dA[i][4] === "Unique") {
          sA.getRange(i + 1, 6).setValue("Terminé");
        } else {
          const newDate = new Date(dA[i][2]);
          if (dA[i][4] === "Hebdomadaire") newDate.setDate(newDate.getDate() + 7);
          else if (dA[i][4] === "Mensuelle") newDate.setMonth(newDate.getMonth() + 1);
          else if (dA[i][4] === "Trimestrielle") newDate.setMonth(newDate.getMonth() + 3);
          sA.getRange(i + 1, 3).setValue(newDate);
        }
      } catch (eEnvoi) {
        erreurs += mailDest + ": " + eEnvoi.toString() + "; ";
      }
    }
    logExecutionAuto_(ss, "envoyerAlertesPartenaires", nbEnvoyes, nbIgnores, erreurs ? 1 : 0, erreurs);
  } catch (e) {
    try {
      const ss2 = SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ");
      logExecutionAuto_(ss2, "envoyerAlertesPartenaires", 0, 0, 1, "CRASH : " + e.toString());
    } catch(e2) {}
  }
}

/**
 * À exécuter UNE SEULE FOIS depuis l'éditeur Apps Script pour installer le trigger quotidien à 8h.
 */
function createAlertsTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === "envoyerAlertesPartenaires") ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger("envoyerAlertesPartenaires").timeBased().everyDays(1).atHour(8).create();
}

// ==========================================
// CRÉATION D'UNE ALERTE DEPUIS LE DOSSIER PARTENAIRE
// ==========================================
/**
 * Notifie MMOK par email et crée une mission pour l'auteur
 * quand un collaborateur (≠ m.mokhtari@hecg.fr) crée ou clôture une alerte.
 * @param {string} action  "creation" | "cloture"
 */
function notifierMMOKEtCreerMission_(ss, p, typeAlerte, idCible, action, msgAlerte) {
  let emailAuteur = String(p.emailAuteur || "").trim().toLowerCase();

  // Fallback : résolution de l'email via p.ref (Personnel col A → col G)
  if (!emailAuteur && p.ref) {
    try {
      const dPerso = getPersonnelDataCached_(ss);
      for (let k = 1; k < dPerso.length; k++) {
        if (String(dPerso[k][0] || "").trim() === String(p.ref).trim()) {
          emailAuteur = String(dPerso[k][6] || "").trim().toLowerCase();
          break;
        }
      }
    } catch(eR) {}
  }

  if (!emailAuteur || emailAuteur === "m.mokhtari@hecg.fr") return;

  const nomAuteur  = String(p.idAuteur || emailAuteur).trim();
  const actionLib  = action === "creation" ? "créé" : "clôturé";
  const now        = new Date();
  const dateStr    = Utilities.formatDate(now, Session.getScriptTimeZone(), "dd/MM/yyyy");
  const heureStr   = Utilities.formatDate(now, Session.getScriptTimeZone(), "HH:mm");

  // --- 1. Email de notification à MMOK ---
  const sujet = "[CRM HECG] " + nomAuteur + " a " + actionLib + " une alerte " + typeAlerte + " (" + idCible + ")";
  const html  = '<div style="font-family:Arial,sans-serif;max-width:600px;margin:0 auto;">'
    + '<div style="background:#1A4E8A;padding:20px;border-radius:12px 12px 0 0;">'
    + '<h2 style="color:#fff;margin:0;font-size:18px;">🔔 Notification CRM HECG</h2></div>'
    + '<div style="background:#f8fafc;padding:20px;border-radius:0 0 12px 12px;border:1px solid #e2e8f0;">'
    + '<p style="font-size:15px;color:#1e293b;"><strong>' + nomAuteur + '</strong> a <strong>' + actionLib
    + '</strong> une alerte <strong>' + typeAlerte + ' ' + idCible + '</strong>.</p>'
    + '<div style="background:#fff;border-left:4px solid #F26522;padding:12px 16px;margin:16px 0;border-radius:4px;">'
    + '<p style="margin:0;color:#475569;font-size:13px;white-space:pre-wrap;">' + msgAlerte + '</p></div>'
    + '<p style="font-size:12px;color:#94a3b8;">Le ' + dateStr + ' à ' + heureStr + '</p></div></div>';
  try {
    GmailApp.sendEmail("m.mokhtari@hecg.fr", sujet, msgAlerte, { htmlBody: html, name: "CRM HECG" });
  } catch(eM) { console.error("notifierMMOK mail error: " + eM.message); }

  // --- 2. Mission pour l'auteur ---
  let sheet;
  try { sheet = getSheetSafe_(ss, "MISSIONS"); }
  catch(e) {
    sheet = ss.insertSheet("MISSIONS");
    sheet.appendRow(["ID","Date","Heure","Email_Dest","Nom_Collab","CC","Objet","Corps","Statut","Notes","Date_Maj"]);
    sheet.setFrozenRows(1);
    sheet.getRange("1:1").setFontWeight("bold");
  }
  let nomCollab = nomAuteur;
  try {
    const dP2 = getPersonnelDataCached_(ss);
    for (let k = 1; k < dP2.length; k++) {
      if (String(dP2[k][6] || "").trim().toLowerCase() === emailAuteur) {
        nomCollab = (String(dP2[k][2] || "") + " " + String(dP2[k][1] || "")).trim();
        break;
      }
    }
  } catch(eP) {}
  const idMsn  = "MSN-" + now.getTime() + "-" + Math.floor(Math.random() * 1000);
  const objet  = "[" + (action === "creation" ? "Alerte créée" : "Alerte clôturée") + "] " + typeAlerte + " " + idCible + " – " + msgAlerte.substring(0, 50);
  sheet.appendRow([idMsn, dateStr, heureStr, emailAuteur, nomCollab, "", objet, msgAlerte, "Attribué", "", now, "", "", String(p.emailAuteur || emailAuteur)]);
  logAction_(p.idAuteur || "Système", p.roleAuteur || "Auto", "Création", "Missions", idCible,
    "Mission auto créée (" + action + " alerte " + typeAlerte + ") pour " + nomAuteur);
}

function handleSetPartnerAlert_(p, ss) {
  try {
    const sheet = getSheetSafe_(ss, "ALERTES_PARTENAIRES");
    const newId = "AL" + Math.floor(1000 + Math.random() * 9000);

    const idPartenaire = String(p.targetId || p.partnerId || p.id_partenaire || p.id || "").trim().toUpperCase();
    if (!idPartenaire) return createJsonResponse_({ success: false, message: "Impossible de créer une alerte sans nom d'entreprise. Veuillez sélectionner un partenaire valide." });
    
    const newRow = [
      newId,
      idPartenaire,                           // Col B : ID de l'entreprise
      p.date || p.dateAlerte || new Date(),   // Col C : Date
      p.message || p.msg || "Relance à effectuer", // Col D : Message
      p.frequence || p.freq || "Unique",      // Col E : Fréquence
      "À faire",                              // Col F : Statut
      p.destinataire || "m.mokhtari@hecg.fr", // Col G : Email
      p.emailAuteur || p.idAuteur || ""       // Col H : Auteur
    ];
    
    sheet.appendRow(newRow);
    const dateAlerte = (p.date || p.dateAlerte) ? new Date(p.date || p.dateAlerte).toLocaleDateString('fr-FR') : "?";
    const msgApercu = (p.message || p.msg || "Relance").substring(0, 60);
    logAction_(p.idAuteur, p.roleAuteur, "Création", "Alertes Partenaires", idPartenaire, "Alerte programmée le " + dateAlerte + " : « " + msgApercu + " » (" + (p.frequence || p.freq || "Unique") + ")");
    const msnId = creerMissionDepuisAlerte_(ss, p, "Partenaire", idPartenaire);
    notifierMMOKEtCreerMission_(ss, p, "Partenaire", idPartenaire, "creation", p.message || p.msg || "Relance");
    _invalidatePartnerAlertsCache_();
    const msgRetour = msnId ? "Alerte créée + Mission " + msnId + " déclenchée !" : "Alerte créée avec succès dans la base !";
    return createJsonResponse_({ success: true, message: msgRetour, missionId: msnId || null });
  } catch(e) {
    return createJsonResponse_({ success: false, message: "Erreur Serveur : " + e.toString() });
  }
}
// FONCTION POUR RÉCUPÉRER TOUS LES DÉTAILS D'UN PARTENAIRE (HISTORIQUE, ALTERNANTS, ETC.)
function handleGetPartnerDetails_(params, ss) {
  const id = String(params.targetId || "").trim().toUpperCase();
  // Cache par entreprise (20s) : cette fiche lit ~6 feuilles complètes à chaque
  // ouverture, ce qui rendait l'ouverture directe d'un dossier entreprise lente.
  return getEntityCachedJsonResponse_('partner_details', id, 20, function() {
  try {
    const sheetPart = getSheetSafe_(ss, "PARTENARIAT");
    const dP = sheetPart.getDataRange().getValues();
    let info = null;
    const contacts = [];
    const colDateCrea = (dP[0] || []).findIndex(h => String(h || "").trim().toLowerCase() === DATE_CREATION_HEADER.toLowerCase());
    // Date de création de l'entreprise = plus ancienne date de ses contacts, seulement si
    // TOUS ses contacts en ont une (sinon l'entreprise existait avant la mise en place).
    let dateCreaEnt = null, dateCreaEntComplete = true;

    for (let i = 1; i < dP.length; i++) {
      if (String(dP[i][1]).trim().toUpperCase() === id) {
        if (!info) info = { entreprise: String(dP[i][2] || "").trim(), _lignesAdr: [] };
        info._lignesAdr.push(_adrDeLigne_(dP[i], _adrColsLecture_(dP[0])));
        contacts.push({
          id_contact: String(dP[i][0] || "").trim(),
          nom: String(dP[i][3] || "").trim(),
          prenom: String(dP[i][4] || "").trim(),
          tel: String(dP[i][5] || "").trim(),
          mail: String(dP[i][6] || "").trim(),
          tel2: String(dP[i][9] || "").trim(),
          mail2: String(dP[i][8] || "").trim(),
          poste: String(dP[i][13] || "").trim(),
          is_ma: String(dP[i][14] || "Non").trim(),
          dateCreation: colDateCrea >= 0 ? _formatDateCreation_(dP[i][colDateCrea]) : ""
        });
        const vCrea = _dateCreationToDate_(colDateCrea >= 0 ? dP[i][colDateCrea] : "");
        if (vCrea) { if (!dateCreaEnt || vCrea < dateCreaEnt) dateCreaEnt = vCrea; }
        else dateCreaEntComplete = false;
      }
    }

    if (!info) return createJsonResponse_({ success: false, message: "Entreprise introuvable" });
    info.dateCreation = (dateCreaEnt && dateCreaEntComplete) ? _formatDateCreation_(dateCreaEnt) : "";
    const adrRef = _adrReference_(info._lignesAdr);
    delete info._lignesAdr;
    Object.assign(info, { adresse: adrRef.adresse, cp: adrRef.cp, ville: adrRef.ville, complement: adrRef.complement, lat: adrRef.lat, lon: adrRef.lon, adrStatut: adrRef.statut, siret: adrRef.siret });

    const dataEtu = getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues();
    const nomEntLower = info.entreprise.toLowerCase();
    const alternants = dataEtu
      .filter(r => {
        const statut = String(r[13] || "").toLowerCase();
        if (statut.includes("sorti") || statut.includes("diplômé") || statut.includes("diplome")) return false;
        const entId = String(r[11] || "").trim().toUpperCase();
        if (entId === id) return true;
        // Fallback : col L vide mais col V correspond au nom de l'entreprise
        return !entId && String(r[21] || "").trim().toLowerCase() === nomEntLower;
      })
      .map(r => ({ id: String(r[0]).trim(), nom: r[3] + " " + r[2], prenom: String(r[3]).trim(), nomFamille: String(r[2]).trim(), classe: r[14] }));
    
    // --- LA CORRECTION EST ICI : ON UTILISE SUIVI_PARTENARIAT ---
    const suivi = getSheetSafe_(ss, "SUIVI_PARTENARIAT").getDataRange().getValues()
      .filter(r => String(r[0]).trim().toUpperCase() === id)
      .map(r => ({ 
        auteur: r[1], // Colonne B
        date: r[2],   // Colonne C
        texte: r[3]   // Colonne D (Compte_rendu)
      }))
      .reverse(); // Pour avoir les plus récents en haut
    
    let alertes = [];
    try { alertes = getSheetSafe_(ss, "ALERTES_PARTENAIRES").getDataRange().getValues().filter(r => String(r[1]).trim().toUpperCase() === id).map(r => ({ date: r[2], msg: r[3], freq: r[4], statut: r[5] })); } catch(eA) {}
    let offres = [];
    try { offres = getSheetSafe_(ss, "OFFRES").getDataRange().getValues().filter(r => String(r[4]).trim().toLowerCase() === info.entreprise.toLowerCase()).map(r => ({ poste: r[14], url: r[1], etat: r[9] })); } catch(eO) {}

    let anciensAlternants = [];
    try {
      const wsA = ss.getSheetByName("ANCIENS_ALTERNANTS");
      if (wsA && wsA.getLastRow() > 1) {
        // Construire un map idEtu → infos actuelles (pour enrichir avec classe/campus si manquants dans l'historique)
        // Réutilise dataEtu déjà chargé plus haut au lieu de relire toute la feuille ETUDIANTS.
        const etuMap = {};
        try {
          for (let ei = 1; ei < dataEtu.length; ei++) {
            const eid = String(dataEtu[ei][0]).trim();
            if (eid) etuMap[eid] = { classe: String(dataEtu[ei][14]||""), campus: String(dataEtu[ei][22]||""), mail: String(dataEtu[ei][4]||""), tel: String(dataEtu[ei][5]||"") };
          }
        } catch(eMap) {}
        anciensAlternants = wsA.getDataRange().getValues()
          .slice(1)
          .filter(r => String(r[1]).trim().toUpperCase() === id && String(r[6]) !== "Erreur")
          .map(r => {
            const idEtu = String(r[2]).trim();
            const info = etuMap[idEtu] || {};
            let dateStr = "";
            if (r[5]) { try { dateStr = Utilities.formatDate(new Date(r[5]), Session.getScriptTimeZone(), "dd/MM/yyyy"); } catch(e) { dateStr = String(r[5]); } }
            return {
              id:     String(r[0]),
              idEtu:  idEtu,
              nom:    r[3],
              prenom: r[4],
              date:   dateStr,
              status: String(r[6]),
              classe: String(r[8]||"") || info.classe || "",
              campus: String(r[9]||"") || info.campus || "",
              motif:  String(r[10]||""),
              mail:   info.mail || "",
              tel:    info.tel || ""
            };
          });
      }
    } catch(eAnc) {}

    // Score quotidien (identique à handleGetPartners_) : +1 point/jour tant que
    // l'entreprise a au moins un étudiant Inscrit/Préinscrit, calculé une fois par jour
    // par calculerScoreQuotidienEntreprises(). On se contente ici de le lire.
    let score = 0, scoreNbAlt = 0, scorePtsJour = 0;
    try {
      const dS = _getOrCreateScoreEntreprisesSheet_(ss).getDataRange().getValues();
      for (let i = 1; i < dS.length; i++) if (String(dS[i][0] || "").trim().toUpperCase() === id) { score = Math.round(Number(dS[i][1]) || 0); scoreNbAlt = Number(dS[i][4]) || 0; scorePtsJour = Number(dS[i][5]) || 0; break; }
    } catch (eS) {}

    return createJsonResponse_({ success: true, data: { info, contacts, alternants, suivi, alertes, offres, anciensAlternants, score, scoreNbAlt, scorePtsJour } });
  } catch (e) {
    return createJsonResponse_({ success: false, message: e.toString() });
  }
  });
}

// Invalide le cache de handleGetPartnerDetails_ pour une entreprise précise
function _invalidatePartnerDetailsCache_(id) {
  bumpEntityCacheVersion_('partner_details', String(id || "").trim().toUpperCase());
}

function handleUpdateEnterprise_(p, ss) {
  try {
    const sheet = getSheetSafe_(ss, "PARTENARIAT");
    const data = sheet.getDataRange().getValues();
    const idCible = String(p.id_entreprise).trim().toUpperCase();
    let found = false;
    const changes = [];
    // Une entreprise a une ligne par contact dans PARTENARIAT : on doit mettre à jour
    // toutes les lignes correspondantes. On modifie le tableau en mémoire et on écrit
    // en UN SEUL appel setValues() par ligne (au lieu de jusqu'à 4 appels setValue()
    // séparés par ligne) pour limiter le nombre d'aller-retours vers Google Sheets —
    // c'était la cause probable des sauvegardes très lentes sur les entreprises ayant
    // plusieurs contacts.
    const rowsToWrite = []; // { rowIndex1Based, values }
    // Adresse : normalisée (adresses.gs) et recopiée sur TOUS les contacts de l'entreprise
    const majAdresse = p.adresse !== undefined || p.cp !== undefined || p.ville !== undefined;
    const adrC = majAdresse ? _adrCols_(sheet) : null;
    const adrNew = majAdresse ? _adrDepuisSaisie_(p) : null;
    // Une adresse choisie sans SIRET (BAN, saisie libre) ne doit JAMAIS effacer le SIRET existant
    if (adrNew && !adrNew.siret) {
      const lignesEnt = [];
      for (let k = 1; k < data.length; k++) if (String(data[k][1]).trim().toUpperCase() === idCible) lignesEnt.push(_adrDeLigne_(data[k], adrC));
      adrNew.siret = _siretDesLignes_(lignesEnt);
    }
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][1]).trim().toUpperCase() === idCible) {
        if (!found) {
          // Capture des anciennes valeurs sur la première ligne trouvée
          if (p.nouveauNom !== undefined && p.nouveauNom && data[i][2] !== p.nouveauNom) changes.push("Nom: " + data[i][2] + " → " + p.nouveauNom);
          if (majAdresse) {
            const avant = _adrTexte_(_adrDeLigne_(data[i], adrC)), apres = _adrTexte_(adrNew);
            if (avant !== apres) changes.push("Adresse : « " + (avant || "-") + " » → « " + (apres || "-") + " » [" + (adrNew.statut || "vide") + "]");
          }
        }
        const rowCopy = data[i].slice();
        if (p.nouveauNom !== undefined && p.nouveauNom) rowCopy[2] = p.nouveauNom;
        if (majAdresse) _adrDansLigne_(rowCopy, adrC, adrNew);
        rowsToWrite.push({ rowIndex1Based: i + 1, values: rowCopy });
        found = true;
      }
    }
    rowsToWrite.forEach(function(r) {
      sheet.getRange(r.rowIndex1Based, 1, 1, r.values.length).setValues([r.values]);
    });
    if (found) {
      const logDetail = changes.length > 0 ? changes.join(" | ") : "Mise à jour fiche entreprise";
      logAction_(p.idAuteur, p.roleAuteur, "Modification", majAdresse ? "Entreprise — adresse" : "Entreprise", idCible, logDetail);
      _invalidatePartnersCache_();
      _invalidatePartnerDetailsCache_(idCible);
      return createJsonResponse_({ success: true, adresse: adrNew });
    }
    return createJsonResponse_({ success: false, message: "ID non trouvé" });
  } catch (e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleUpdateContact_(p, ss) {
  try {
    const sheet = getSheetSafe_(ss, "PARTENARIAT");
    const data = sheet.getDataRange().getValues();
    const idCible = String(p.id_contact).trim();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === idCible) {
        const oldRow = data[i];
        const changes = [];
        const nomComplet = (oldRow[4] || "") + " " + (oldRow[3] || "");
        if (p.nom !== undefined && oldRow[3] !== p.nom) changes.push("Nom: " + (oldRow[3] || "-") + " → " + p.nom);
        if (p.prenom !== undefined && oldRow[4] !== p.prenom) changes.push("Prénom: " + (oldRow[4] || "-") + " → " + p.prenom);
        if (p.tel !== undefined && String(oldRow[5]) !== String(p.tel)) changes.push("Tél: " + (oldRow[5] || "-") + " → " + p.tel);
        if (p.mail !== undefined && oldRow[6] !== p.mail) changes.push("Mail: " + (oldRow[6] || "-") + " → " + p.mail);
        if (p.mail2 !== undefined && oldRow[8] !== p.mail2) changes.push("Mail2: " + (oldRow[8] || "-") + " → " + p.mail2);
        if (p.tel2 !== undefined && String(oldRow[9]) !== String(p.tel2)) changes.push("Tél2: " + (oldRow[9] || "-") + " → " + p.tel2);

        // Un seul appel setValues() groupé au lieu de jusqu'à 8 appels setValue() séparés
        const rowCopy = oldRow.slice();
        if (p.nom !== undefined) rowCopy[3] = p.nom;
        if (p.prenom !== undefined) rowCopy[4] = p.prenom;
        if (p.tel !== undefined) rowCopy[5] = p.tel;
        if (p.mail !== undefined) rowCopy[6] = p.mail;
        if (p.mail2 !== undefined) rowCopy[8] = p.mail2;
        if (p.tel2 !== undefined) rowCopy[9] = p.tel2;
        if (p.poste !== undefined) rowCopy[13] = p.poste;
        if (p.is_ma !== undefined) rowCopy[14] = p.is_ma;
        sheet.getRange(i + 1, 1, 1, rowCopy.length).setValues([rowCopy]);

        const logDetail = "Contact " + nomComplet.trim() + (changes.length > 0 ? " | " + changes.join(" | ") : " — coordonnées mises à jour");
        logAction_(p.idAuteur, p.roleAuteur, "Modification", "Contact", idCible, logDetail);
        _invalidatePartnersCache_();
        _invalidatePartnerDetailsCache_(oldRow[1]);
        return createJsonResponse_({ success: true });
      }
    }
    return createJsonResponse_({ success: false, message: "Contact introuvable" });
  } catch (e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleDeleteContact_(p, ss) {
  if (!String(p.motif || "").trim()) return createJsonResponse_({ success: false, message: "Le motif de suppression est obligatoire." });
  try {
    const sheet = getSheetSafe_(ss, "PARTENARIAT");
    const data = sheet.getDataRange().getValues();
    const idCible = String(p.id_contact).trim();
    for (let i = data.length - 1; i >= 1; i--) {
      if (String(data[i][0]).trim() === idCible) {
        const nomContact = (data[i][4] || "") + " " + (data[i][3] || "");
        const nomEnt = data[i][2] || "?";
        _archiveItem_(ss, "Contact", p.emailAuteur || p.idAuteur, p.motif || "", idCible, { row: data[i], nomContact: nomContact.trim(), nomEntreprise: nomEnt });
        sheet.deleteRow(i + 1);
        logAction_(p.idAuteur, p.roleAuteur, "Suppression", "Contact", idCible, "A supprimé le contact " + nomContact.trim() + " (Entreprise : " + nomEnt + ") — Motif : " + (p.motif || "Non précisé"));
        notifierSuppression_(p.idAuteur, p.roleAuteur, "Contact entreprise supprimé", nomContact.trim() + " — " + nomEnt + " — Motif : " + (p.motif || "Non précisé"));
        _invalidatePartnersCache_();
        _invalidatePartnerDetailsCache_(data[i][1]);
        return createJsonResponse_({ success: true });
      }
    }
    return createJsonResponse_({ success: false, message: "Contact introuvable" });
  } catch (e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// 1. FONCTION POUR PARTAGER UNE OFFRE À UN ÉTUDIANT
function handlePartagerOffre_(p, ss) {
  try {
    const sheetPartages = getSheetSafe_(ss, "PARTAGES");
    const dataPartages = sheetPartages.getDataRange().getValues();
    const sheetOffres = getSheetSafe_(ss, "OFFRES");
    const dataOffres = sheetOffres.getDataRange().getValues();
    const dataEtu = getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues();

    const offreRow = dataOffres.find(r => String(r[0]).trim() === String(p.id_offre).trim());
    if (!offreRow) return createJsonResponse_({ success: false, message: "Offre introuvable." });

    const infoMail = { poste: offreRow[14] || "Offre", ent: offreRow[4] || "Entreprise", url: offreRow[1] };
    let cibles = [];
    const now = new Date();

    let isExplicitMode = false;
    if (p.emailsCibles && Array.isArray(p.emailsCibles) && p.emailsCibles.length > 0) {
      // Mode liste explicite : l'utilisateur a sélectionné les destinataires dans le modal
      isExplicitMode = true;
      p.emailsCibles.forEach(rawMail => {
        const mail = String(rawMail || "").trim().toLowerCase();
        if (!mail.includes('@')) return;
        let prenom = mail.split('@')[0], nom = "", classeEtu = "";
        let id = 'EXT-' + mail;
        for (let i = 1; i < dataEtu.length; i++) {
          if (String(dataEtu[i][4]).trim().toLowerCase() === mail) {
            prenom = String(dataEtu[i][3] || prenom);
            nom = String(dataEtu[i][2] || "");
            classeEtu = String(dataEtu[i][14] || "");
            id = dataEtu[i][0];
            break;
          }
        }
        if (!cibles.some(c => c.mail === mail)) cibles.push({ id, mail, prenom, nom, classe: classeEtu });
      });
    } else {
      // Mode filtrage par classe (comportement existant)
      for (let i = 1; i < dataEtu.length; i++) {
        let id = dataEtu[i][0];
        let prenom = dataEtu[i][3];
        let mail = String(dataEtu[i][4]).trim();
        let statut = String(dataEtu[i][13]).toLowerCase();
        let classe = String(dataEtu[i][14]).trim();
        let typo = String(dataEtu[i][20]).toLowerCase();
        let estEnRecherche = statut.includes("recherche");
        let estLegitime = typo.includes("inscrit");
        let estExclu = typo.includes("sorti") || typo.includes("refus") || statut.includes("alternance") || statut.includes("initial") || statut.includes("placé") || statut.includes("contrat") || statut.includes("non su");
        if (estEnRecherche && estLegitime && !estExclu && mail.includes('@')) {
          let matchClasse = true;
          if (p.classesCibles && p.classesCibles.length > 0 && !p.classesCibles.includes("TOUS")) {
            matchClasse = p.classesCibles.includes(classe);
          }
          if (matchClasse) cibles.push({ id, mail, prenom, nom: String(dataEtu[i][2] || ""), classe });
        }
      }
    }

    if (cibles.length === 0) return createJsonResponse_({ success: false, message: "Aucun étudiant ne correspond aux critères (Inscrit/Préinscrit en recherche de cette classe)." });

    // Mise à jour du statut AVANT l'envoi : si le script time out pendant les emails,
    // le statut est déjà correct dans le sheet.
    // Une offre partagée est forcément « Vérifiée » (col. J) et « Partagée » (col. N) — demande direction 2026-11-10.
    for (let i = 1; i < dataOffres.length; i++) {
      if (String(dataOffres[i][0]).trim() === String(p.id_offre).trim()) {
        const ligneJN = sheetOffres.getRange(i + 1, 10, 1, 5).getValues()[0];   // J..N
        ligneJN[0] = "Vérifiée"; ligneJN[4] = "Partagée";
        sheetOffres.getRange(i + 1, 10, 1, 5).setValues([ligneJN]);
        break;
      }
    }
    SpreadsheetApp.flush();
    _invalidateOffresCache_();

    // Émetteur du partage : nommé dans le mail, en copie, et destinataire des réponses
    const emetteurMail = String(p.emailAuteur || "").trim().toLowerCase();
    let emetteurNom = String(p.nomAuteur || p.idAuteur || "").trim();
    try {
      const dPers = getPersonnelDataCached_(ss);
      for (let k = 1; k < dPers.length; k++) {
        if (emetteurMail && String(dPers[k][6] || "").trim().toLowerCase() === emetteurMail) {
          emetteurNom = (String(dPers[k][2] || "") + " " + String(dPers[k][1] || "").toUpperCase()).trim() || emetteurNom;
          break;
        }
      }
    } catch (ePers) {}
    // Nom + mail uniquement (pas de fonction) — demande direction 2026-11-10
    const libEmetteur = emetteurNom || "l'équipe HECG";

    let nbAjoutes = 0;
    var mailsEnvoyes = [];
    var sujetOffre = "Nouvelle offre ciblée : " + infoMail.poste;
    var corpsOffre = "";
    var recap = [];
    cibles.forEach(etu => {
      const dejaFait = dataPartages.some(r => String(r[0]).trim() === String(etu.id).trim() && String(r[1]).trim() === String(p.id_offre).trim());
      // En mode explicite, on envoie à tous les destinataires sélectionnés même s'ils ont déjà reçu l'offre.
      // En mode automatique, on respecte le filtre anti-doublon.
      const shouldSend = isExplicitMode || !dejaFait;
      if (shouldSend) {
        if (!dejaFait) {
          sheetPartages.appendRow([etu.id, p.id_offre, now, "Partagée"]);
          _invalidateStudentDetailsCache_(String(etu.id).trim()); // l'offre apparaît tout de suite dans le dossier
        }
        try {
          const msgCorps = String(p.messagePersonnalise || "").trim() || "Vous pouvez postuler directement depuis votre dossier étudiant HECG.";
          const corps = `<div style="font-family:Arial; padding:20px; border:1px solid #eee; border-radius:15px;"><h2 style="color:#1A4E8A;">Bonjour ${etu.prenom},</h2><p><b>${libEmetteur}</b> a sélectionné une nouvelle offre pour votre profil :</p><div style="background:#f9f9f9; padding:15px; border-left:5px solid #F26522; margin:20px 0;"><b style="font-size:16px;">${infoMail.poste}</b><br><span>Entreprise : ${infoMail.ent}</span></div><p>${msgCorps}</p><a href="${infoMail.url}" style="display:inline-block; padding:12px 25px; background:#F26522; color:white; text-decoration:none; border-radius:8px; font-weight:bold;">Voir l'annonce</a><p style="margin-top:18px;font-size:13px;color:#64748b">Offre partagée par ${libEmetteur}${emetteurMail ? ` — <a href="mailto:${emetteurMail}" style="color:#1A4E8A">${emetteurMail}</a>` : ""}. Vous pouvez répondre directement à ce mail pour toute question.</p></div>`;
          corpsOffre = corps;
          const optMail = { htmlBody: corps + getSignatureHTML() };
          // Plus de copie par étudiant : l'émetteur reçoit un récapitulatif unique (demande direction 2026-12-14)
          if (emetteurMail.indexOf("@") > 0 && emetteurMail !== etu.mail) { optMail.replyTo = emetteurMail; }
          GmailApp.sendEmail(etu.mail, sujetOffre, "", optMail);
          mailsEnvoyes.push(etu.mail);
          recap.push({ etu: etu, ok: true, deja: dejaFait });
        } catch(e) { recap.push({ etu: etu, ok: false, deja: dejaFait, err: String(e.message || e) }); }
        nbAjoutes++;
      }
    });
    logAction_(p.idAuteur, p.roleAuteur, "Action", "Offres", p.id_offre, "A partagé l'offre avec " + nbAjoutes + " étudiant(s) — offre passée en Vérifiée / Partagée" + (emetteurMail ? " — récapitulatif unique à l'émetteur (" + emetteurMail + ")" : ""));
    // Récapitulatif unique envoyé à l'émetteur (remplace les copies par étudiant)
    if (recap.length > 0 && emetteurMail.indexOf("@") > 0) {
      try {
        const esc = x => String(x == null ? "" : x).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
        const td = 'style="padding:6px 10px;border-bottom:1px solid #eee"';
        const lignes = recap.map(r => `<tr><td ${td}>${esc((String(r.etu.nom || "").toUpperCase() + " " + r.etu.prenom).trim())}</td><td ${td}>${esc(r.etu.classe || "")}</td><td ${td}>${esc(r.etu.mail)}</td><td ${td}>${r.ok ? (r.deja ? "Renvoyé" : "Envoyé") : "<span style='color:#b91c1c'>Échec : " + esc(r.err) + "</span>"}</td></tr>`).join("");
        const nbOk = recap.filter(r => r.ok).length;
        const corpsRecap = `<div style="font-family:Arial;padding:20px"><h2 style="color:#1A4E8A;margin:0 0 10px">Récapitulatif de partage</h2><p>Bonjour ${esc(emetteurNom.split(" ")[0] || "")},</p><p>Vous avez partagé l'offre <b>${esc(infoMail.poste)}</b> (${esc(infoMail.ent)}) avec <b>${nbOk}</b> étudiant(s)${nbOk < recap.length ? " — " + (recap.length - nbOk) + " échec(s)" : ""}. L'offre est passée en « Vérifiée » et « Partagée ».</p><table style="border-collapse:collapse;font-size:13px;width:100%"><thead><tr style="background:#f1f5f9;text-align:left"><th style="padding:6px 10px">Étudiant</th><th style="padding:6px 10px">Classe</th><th style="padding:6px 10px">Mail</th><th style="padding:6px 10px">Envoi</th></tr></thead><tbody>${lignes}</tbody></table>${infoMail.url ? `<p style="margin-top:14px"><a href="${infoMail.url}" style="color:#1A4E8A">Voir l'annonce</a></p>` : ""}</div>`;
        GmailApp.sendEmail(emetteurMail, "Récapitulatif — offre partagée : " + infoMail.poste + " (" + nbOk + " étudiant" + (nbOk > 1 ? "s" : "") + ")", "", { htmlBody: corpsRecap + getSignatureHTML() });
        logAction_(p.idAuteur, p.roleAuteur, "Action", "Offres — Récapitulatif partage", p.id_offre, "Récapitulatif envoyé à " + emetteurMail + " (" + nbOk + "/" + recap.length + ")");
      } catch (eRecap) {}
    }
    if (mailsEnvoyes.length > 0) {
      logMailDetail_(ss, {
        auteur: p.idAuteur || "Système",
        categorie: "Offre partagée",
        sousCat: infoMail.poste + " — " + infoMail.ent,
        objet: sujetOffre,
        destinataires: emetteurMail ? mailsEnvoyes.concat(["cc : " + emetteurMail]) : mailsEnvoyes,
        corps: corpsOffre,
        sourceId: p.id_offre
      });
    }
    return createJsonResponse_({ success: true, message: nbAjoutes + " partage(s) effectué(s). L'offre est passée en « Vérifiée » et « Partagée »." + (emetteurMail ? " Vous êtes en copie des mails et recevez un récapitulatif." : "") });
  } catch(e) { return createJsonResponse_({ success: false, message: "Erreur serveur : " + e.toString() }); }
}

// 2. FONCTION POUR ENREGISTRER QUAND UN ÉTUDIANT CLIQUE SUR "POSTULER"
function handlePostulerOffre_(p, ss) {
  try {
    const sheet = getSheetSafe_(ss, "PARTAGES");
    const data = sheet.getDataRange().getValues();
    const idx = _indexEtudiantsPourPartages_(getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues());
    const idEtu = String(p.id_etu || "").trim().toUpperCase();
    for (let i = 1; i < data.length; i++) {
      if (String(_resoudreEtuPartage_(idx, data[i][0]) || "").toUpperCase() === idEtu && String(data[i][1]).trim() === String(p.id_offre).trim()) {
        sheet.getRange(i + 1, 4).setValue("Postulée");
        _invalidateStudentDetailsCache_(String(p.id_etu).trim());
        logAction_(p.idAuteur, p.roleAuteur, "Action", "Candidature", p.id_etu, "L'étudiant a cliqué sur POSTULER pour l'offre " + p.id_offre);
        return createJsonResponse_({ success: true });
      }
    }
    return createJsonResponse_({ success: false });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}
// Toute offre parue il y a plus de 14 jours passe en « Obsolète » (col J), partagée ou non
// (décision direction 18/12/2026). Les offres partagées restent visibles dans les dossiers,
// signalées « expirées ». Appelée automatiquement à la fin de chaque toutAspirer (06h / 17h).
function _dateOffre_(v) {
  if (v instanceof Date) return isNaN(v) ? null : v;
  const t = String(v || "").trim(); if (!t) return null;
  const m = t.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:\s+(\d{1,2}):(\d{2}))?/);
  if (m) return new Date(+m[3], +m[2] - 1, +m[1], +(m[4] || 0), +(m[5] || 0));
  const d = new Date(t); return isNaN(d) ? null : d;
}
function nettoyerOffresPerimees() {
  const ss = SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ");
  const sheet = getSheetSafe_(ss, "OFFRES");
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return 0;
  const limite = Date.now() - 14 * 24 * 3600 * 1000;
  const colJ = data.map(r => [r[9]]);
  const ids = {}; let nb = 0; const exemples = [];
  for (let i = 1; i < data.length; i++) {
    const q = String(data[i][9] || "").trim();
    if (/obsol|pourvue/i.test(q)) continue;
    const d = _dateOffre_(data[i][2]);
    if (!d || d.getTime() >= limite) continue;
    colJ[i][0] = "Obsolète"; nb++;
    ids[String(data[i][0] || "").trim()] = true;
    if (exemples.length < 15) exemples.push((data[i][14] || "?") + " chez " + (data[i][4] || "?"));
  }
  if (!nb) return 0;
  sheet.getRange(1, 10, colJ.length, 1).setValues(colJ);
  _invalidateOffresCache_();
  // Dossiers étudiants ayant reçu une de ces offres : vider leur cache pour afficher « expirée »
  try {
    const idx = _indexEtudiantsPourPartages_(getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues());
    const vus = {};
    getSheetSafe_(ss, "PARTAGES").getDataRange().getValues().forEach(r => {
      if (!ids[String(r[1] || "").trim()]) return;
      const etu = String(_resoudreEtuPartage_(idx, r[0]) || r[0] || "").trim();
      if (etu && !vus[etu]) { vus[etu] = true; _invalidateStudentDetailsCache_(etu); }
    });
  } catch (eC) { console.log("Invalidation caches dossiers : " + eC); }
  try { logAction_("Système", "Auto", "Action", "Offres — obsolescence auto", "OFFRES", nb + " offre(s) de plus de 14 jours passée(s) en Obsolète : " + exemples.join(" · ") + (nb > exemples.length ? "…" : "")); } catch (eL) {}
  console.log("Obsolescence : " + nb + " offre(s) passée(s) en Obsolète");
  return nb;
}
function handleDeleteOffre_(p, ss) {
  if (!String(p.motif || "").trim()) return createJsonResponse_({ success: false, message: "Le motif de suppression est obligatoire." });
  try {
    const sheet = getSheetSafe_(ss, "OFFRES");
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(p.id)) {
        const oldRow = data[i];
        const infoLog = (oldRow[14] || "?") + " chez " + (oldRow[4] || "?") + " (" + (oldRow[9] || "?") + ")";
        _archiveItem_(ss, "Offre", p.emailAuteur || p.idAuteur, p.motif || "", p.id, { row: oldRow, label: infoLog });
        sheet.deleteRow(i + 1);
        const sheetP = getSheetSafe_(ss, "PARTAGES");
        const dataP = sheetP.getDataRange().getValues();
        for (let j = dataP.length - 1; j >= 1; j--) {
          if (String(dataP[j][1]) === String(p.id)) sheetP.deleteRow(j + 1);
        }
        logAction_(p.idAuteur, p.roleAuteur, "Suppression", "Offres", p.id, "A supprimé l'offre : " + infoLog + " — Motif : " + (p.motif || "Non précisé"));
        _invalidateOffresCache_();
        return createJsonResponse_({ success: true });
      }
    }
    return createJsonResponse_({ success: false });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// --- JOURNAL TRACÉ DES OFFRES ---
function _getSuiviOffresSheet_(ss) {
  let ws = ss.getSheetByName("SUIVI_OFFRES");
  if (!ws) {
    ws = ss.insertSheet("SUIVI_OFFRES");
    ws.appendRow(["ID", "ID_Offre", "Auteur", "Date", "Note"]);
    ws.setFrozenRows(1);
  }
  return ws;
}

function handleAddOffreNote_(p, ss) {
  try {
    if (!p.id_offre || !p.texte) return createJsonResponse_({ success: false, message: "Paramètres manquants." });
    const ws = _getSuiviOffresSheet_(ss);
    const id = "ON-" + Date.now();
    ws.appendRow([id, String(p.id_offre).trim(), p.idAuteur || "Inconnu", new Date(), String(p.texte).trim()]);
    logAction_(p.idAuteur, p.roleAuteur, "Note", "Offres", p.id_offre, "Note ajoutée : " + String(p.texte).substring(0, 80));
    _invalidateOffresCache_(); // la note ajoutée doit apparaître dans le "dernier échange" de getOffres
    return createJsonResponse_({ success: true, id });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleGetOffreNotes_(p, ss) {
  try {
    const ws = _getSuiviOffresSheet_(ss);
    const data = ws.getDataRange().getValues();
    const idCible = String(p.id_offre || "").trim().toUpperCase();
    const notes = [];
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][1]).trim().toUpperCase() === idCible) {
        const d = data[i][3];
        notes.push({
          id: String(data[i][0]),
          auteur: String(data[i][2] || ""),
          date: d instanceof Date ? Utilities.formatDate(d, Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm") : String(d || ""),
          texte: String(data[i][4] || "")
        });
      }
    }
    notes.reverse();
    return createJsonResponse_({ success: true, data: notes });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// --- CRÉATION D'UNE ENTREPRISE ET D'UN CONTACT ---
function handleAddPartner_(p, ss) {
  try {
    const refusInde = _indeRefusEntreprise_(p); if (refusInde) return createJsonResponse_({ success: false, message: refusInde });   // inde.gs (inactif en bêta)
    // 1. On cible l'unique onglet qui gère les entreprises et les contacts
    const sheetPart = getSheetSafe_(ss, "PARTENARIAT"); 

    let idEnt = p.id_entreprise;

    // 2. Si c'est une NOUVELLE entreprise, on génère un ID Entreprise
    if (!idEnt || String(idEnt).trim() === "") {
      idEnt = "ENT" + Utilities.formatDate(new Date(), "GMT", "yyMMddHHmmss");
    }

    // 2 bis. Adresse : une entreprise n'a qu'UNE adresse. Nouveau contact d'une entreprise
    // existante → il hérite de l'adresse de l'entreprise (celle saisie est ignorée).
    // Nouvelle entreprise → adresse normalisée (BAN / SIRENE, voir adresses.gs).
    const adrC = _adrCols_(sheetPart);
    const adrExistante = (p.id_entreprise && String(p.id_entreprise).trim()) ? _adrEntreprise_(ss, idEnt) : null;
    const adr = adrExistante || _adrDepuisSaisie_(p);

    // 3. On crée le nouveau contact lié à cette entreprise
    const idCont = "CONT" + Utilities.formatDate(new Date(), "GMT", "yyMMddHHmmss") + Math.floor(Math.random() * 10);
    
    // 4. On insère tout sur une seule ligne dans PARTENARIAT
    // L'ordre respecte la lecture de votre CRM : ID_Cont | ID_Ent | Nom_Ent | Nom | Prénom | Tel1 | Mail1 | Vide | Mail2 | Tel2
    const nouvelleLigne = [
      idCont,
      idEnt,
      p.nom_entreprise || "",
      p.nom || "",
      p.prenom || "",
      p.tel1 || "",
      p.mail1 || "",
      "",               // Colonne H
      p.mail2 || "",    // Colonne I
      p.tel2 || "",     // Colonne J
      adr.adresse || "",  // Colonne K
      adr.cp || "",       // Colonne L
      adr.ville || "",    // Colonne M
      p.poste || "",    // Colonne N — Poste du contact
      p.is_ma || "Non"  // Colonne O — Maître d'apprentissage
    ];
    
    sheetPart.appendRow(_adrDansLigne_(_withDateCreation_(sheetPart, nouvelleLigne), adrC, adr));

    // 5. On laisse une trace dans l'historique
    // 5. On laisse une trace dans l'historique (avec sécurité sur le nom)
    const auteurReconnu = p.idAuteur || p.auteur || "Inconnu";
    const roleReconnu = p.roleAuteur || p.role || "N/A";
    const isNewEnt = !p.id_entreprise || String(p.id_entreprise).trim() === "";
    const logDetail = (isNewEnt ? "Nouvelle entreprise : " : "Nouveau contact ajouté à : ") + (p.nom_entreprise || "?") + " | Contact : " + (p.prenom || "") + " " + (p.nom || "") + (p.mail1 ? " <" + p.mail1 + ">" : "") + (adr.ville ? " — " + _adrTexte_(adr) + " [" + (adr.statut || "sans adresse") + "]" : "") + (p.poste ? " | Poste : " + p.poste : "");
    logAction_(auteurReconnu, roleReconnu, "Création", isNewEnt ? "Entreprise" : "Contact", idEnt, logDetail);
    _invalidatePartnersCache_();
    _invalidatePartnerDetailsCache_(idEnt);

    return createJsonResponse_({ success: true, message: "Interlocuteur (et entreprise) ajouté avec succès !", id_contact: idCont, id_entreprise: idEnt });

  } catch (e) {
    return createJsonResponse_({ success: false, message: "Erreur d'ajout : " + e.toString() });
  }
}

function handleDeleteEnterprise_(p, ss) {
  if (!String(p.motif || "").trim()) return createJsonResponse_({ success: false, message: "Le motif de suppression est obligatoire." });
  try {
    const sheet = getSheetSafe_(ss, "PARTENARIAT");
    const data = sheet.getDataRange().getValues();
    const idCible = String(p.id_entreprise).trim().toUpperCase();
    let nomEnt = "";
    const rowsToArchive = [];
    const indices = [];
    for (let i = data.length - 1; i >= 1; i--) {
      if (String(data[i][1]).trim().toUpperCase() === idCible) {
        if (!nomEnt) nomEnt = data[i][2];
        rowsToArchive.push(data[i]);
        indices.push(i);
      }
    }
    if (indices.length === 0) return createJsonResponse_({ success: false, message: "Entreprise introuvable" });
    _archiveItem_(ss, "Entreprise", p.emailAuteur || p.idAuteur, p.motif || "", idCible, { rows: rowsToArchive, nomEntreprise: nomEnt });
    for (let i = 0; i < indices.length; i++) sheet.deleteRow(indices[i] + 1);
    logAction_(p.idAuteur, p.roleAuteur, "Suppression", "Entreprise", idCible, "A supprimé «" + nomEnt + "» et ses " + indices.length + " contact(s) — Motif : " + (p.motif || "Non précisé"));
    notifierSuppression_(p.idAuteur, p.roleAuteur, "Entreprise supprimée", nomEnt + " (ID : " + idCible + ") — Motif : " + (p.motif || "Non précisé"));
    _invalidatePartnersCache_();
    _invalidatePartnerDetailsCache_(idCible);
    return createJsonResponse_({ success: true });
  } catch (e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// ==========================================
// SYSTÈME D'ARCHIVAGE
// ==========================================
function _archiveItem_(ss, type, auteur, motif, idOriginal, donneesObj) {
  try {
    var ws = ss.getSheetByName("ARCHIVES");
    if (!ws) {
      ws = ss.insertSheet("ARCHIVES");
      ws.appendRow(["ID_Archive","Type","Date","Heure","Auteur","Motif","ID_Original","Donnees_JSON"]);
      ws.setFrozenRows(1);
    }
    var now = new Date();
    var idArch = "ARC" + now.getTime();
    var dateStr = Utilities.formatDate(now, Session.getScriptTimeZone(), "dd/MM/yyyy");
    var heureStr = Utilities.formatDate(now, Session.getScriptTimeZone(), "HH:mm:ss");
    ws.appendRow([idArch, String(type||""), dateStr, heureStr, String(auteur||""), String(motif||""), String(idOriginal||""), JSON.stringify(donneesObj)]);
    return idArch;
  } catch(e) { Logger.log("Archive error: " + e); return null; }
}

function handleGetArchives_(p, ss) {
  try {
    var ws = ss.getSheetByName("ARCHIVES");
    if (!ws || ws.getLastRow() <= 1) return createJsonResponse_({ success: true, data: [] });
    var data = ws.getDataRange().getValues();
    var list = [];
    for (var i = 1; i < data.length; i++) {
      if (!data[i][0]) continue;
      var donnees = {};
      try { donnees = JSON.parse(String(data[i][7] || "{}")); } catch(eP) { donnees = {}; }
      if (/^Etudiant/.test(String(data[i][1])) && Array.isArray(donnees.row)) donnees.row[1] = "";   // mot de passe jamais renvoyé (la restauration relit la feuille)
      list.push({
        id: String(data[i][0]), type: String(data[i][1]),
        date: String(data[i][2]), heure: String(data[i][3]),
        auteur: String(data[i][4]), motif: String(data[i][5]),
        idOriginal: String(data[i][6]), donnees: donnees
      });
    }
    list.reverse();
    return createJsonResponse_({ success: true, data: list });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleRestoreArchive_(p, ss) {
  try {
    var ws = ss.getSheetByName("ARCHIVES");
    if (!ws) return createJsonResponse_({ success: false, message: "Aucune archive" });
    var data = ws.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]) !== String(p.id_archive)) continue;
      var type = String(data[i][1]).replace(" (Restauré)", "");
      var donnees = {};
      try { donnees = JSON.parse(String(data[i][7])); } catch(eP) {}
      if (type === "Contact" && donnees.row) {
        getSheetSafe_(ss, "PARTENARIAT").appendRow(donnees.row);
      } else if (type === "Entreprise" && donnees.rows) {
        var wsP = getSheetSafe_(ss, "PARTENARIAT");
        donnees.rows.forEach(function(row) { wsP.appendRow(row); });
      } else if (type === "Etudiant" && donnees.row) {
        getSheetSafe_(ss, "ETUDIANTS").appendRow(donnees.row);
      } else if (type === "Offre" && donnees.row) {
        getSheetSafe_(ss, "OFFRES").appendRow(donnees.row);
      } else if (type === "Prospect" && donnees.row) {
        getSheetSafe_(ss, "PROSPECTS").appendRow(donnees.row);
        _invalidateProspectsCache_();
      } else {
        return createJsonResponse_({ success: false, message: "Données d'archive manquantes ou type non supporté" });
      }
      ws.getRange(i + 1, 2).setValue(type + " (Restauré)");
      var label = donnees.nomContact || donnees.nomEntreprise || donnees.nomEtudiant || data[i][6];
      logAction_(p.idAuteur, p.roleAuteur, "Restauration", "Archives", data[i][6], type + " restauré : " + label);
      return createJsonResponse_({ success: true });
    }
    return createJsonResponse_({ success: false, message: "Archive introuvable" });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleLinkMAToStudents_(p, ss) {
  try {
    const sheet = getSheetSafe_(ss, "ETUDIANTS");
    const data = sheet.getDataRange().getValues();
    const ids = Array.isArray(p.ids_etudiants) ? p.ids_etudiants : [];
    const idEnt = String(p.id_entreprise || "").trim();
    const idCont = String(p.id_contact || "").trim();
    const nomEnt = String(p.nom_entreprise || "").trim();
    let updated = 0;
    for (let i = 1; i < data.length; i++) {
      if (ids.includes(String(data[i][0]).trim())) {
        sheet.getRange(i + 1, 12, 1, 2).setValues([[idEnt, idCont]]); // col L-M — id_ent, id_cont
        sheet.getRange(i + 1, 22).setValue(nomEnt);                   // col V — nom entreprise
        updated++;
      }
    }
    logAction_(p.idAuteur, p.roleAuteur, "Liaison MA", "Contact", idCont, "MA rattaché à " + updated + " étudiant(s) de " + nomEnt);
    if (updated > 0) { _invalidatePartnersCache_(); _invalidatePartnerDetailsCache_(idEnt); }
    return createJsonResponse_({ success: true, updated });
  } catch (e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// --- PETIT BLOC A : CALCUL DATE EXPIRATION ---
function calculerDateExpiration_(jours) {
  var date = new Date();
  date.setDate(date.getDate() + jours);
  return date;
}

function aspirerLinkedIn() {
  const ss = SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ");
  const sheet = getSheetSafe_(ss, "OFFRES");
  const label = GmailApp.getUserLabelByName("Alertes/LINKEDIN_ALERTES");
  if (!label) return;
  const threads = label.getThreads();

  // --- MÉMOIRE GLOBALE ---
  const data = sheet.getDataRange().getValues();
  const urlsExistantes = data.map(r => nettoyerURL_(String(r[1])));
  const postesEntreprises = data.map(r => _cleOffreActive_(r).toLowerCase().trim());

  threads.forEach(thread => {
    const htmlBody = thread.getMessages()[0].getBody();
    const regex = /<a href="(https:\/\/www\.linkedin\.com\/comm\/jobs\/view\/[0-9?&_=-]+)"[^>]*>(.*?)<\/a>.*?<span>([^<]+)<\/span>/g;
    let match;

    while ((match = regex.exec(htmlBody)) !== null) {
      let urlOffre = nettoyerURL_(match[1]);
      let poste = match[2].replace(/<[^>]*>/g, '').trim();
      let entreprise = match[3].trim();
      let identifiantUnique = (poste + entreprise).toLowerCase().trim();

      // VÉRIFICATION CROISÉE
      const clsLk = _classerContratOffre_("LK-", "LinkedIn", poste, "", "");
      if (clsLk.code === "non") { _offresEcartees_.push("LinkedIn : " + poste + " (" + clsLk.raison + ")"); continue; } // pas une alternance → non importée
      if (!urlsExistantes.includes(urlOffre) && !postesEntreprises.includes(identifiantUnique)) {
        sheet.appendRow(_sansFormule_(_sansBalises_(["LK-"+Date.now(), urlOffre, new Date(), "LinkedIn", entreprise, "", "", "", "", "À qualifier", "", "", "", "", poste, _typeContratAspire_(clsLk), "Détail sur lien", calculerDateExpiration_(15)])));
        urlsExistantes.push(urlOffre);
        postesEntreprises.push(identifiantUnique);
      }
    }
    thread.removeLabel(label).markRead();
  });
}

function aspirerGoogleAlerts() {
  const ss = SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ");
  const sheet = getSheetSafe_(ss, "OFFRES");
  
  // 1. RECHERCHE
  const threads = GmailApp.search('from:(notify-noreply@google.com OR googlealerts-noreply@google.com)', 0, 20);
  console.log("Conversations examinées : " + threads.length);

  const data = sheet.getDataRange().getValues();
  // L'Anti-doublon : Vu qu'on fabrique l'URL, on vérifie si (Poste + Entreprise) existe déjà !
  const offresExistantes = data.map(r => _cleOffreActive_(r).toLowerCase().trim().replace(/\s+/g, ''));

  let nbNouveautes = 0;

  threads.forEach(thread => {
    const messages = thread.getMessages();
    messages.forEach(msg => {
      // On récupère le texte pur, exactement comme dans notre diagnostic !
      const body = msg.getPlainBody();
      const lignes = body.split('\n').map(l => l.trim()).filter(l => l.length > 0);
      
      // On parcourt les lignes une par une
      for (let i = 0; i < lignes.length; i++) {
        
        // NOTRE POINT DE REPÈRE : Le mot "via "
        if (lignes[i].startsWith("via ") && i >= 3) {
          const plateforme = lignes[i].replace("via ", "").trim();
          const lieu = lignes[i-1];
          const entreprise = lignes[i-2];
          const poste = lignes[i-3];
          
          // Sécurité : On s'assure que ce sont bien des titres et pas des phrases longues
          if (entreprise.length > 60 || poste.length > 120) continue;

          // Création de la clé anti-doublon (Ex: "alternant(e)gestionnairepaiehexanet")
          const cleDoublon = (poste + entreprise).toLowerCase().replace(/\s+/g, '');

          const clsGo = _classerContratOffre_("GO-", plateforme, poste, "", "");
          if (clsGo.code === "non") { _offresEcartees_.push(plateforme + " : " + poste + " (" + clsGo.raison + ")"); continue; } // pas une alternance → non importée

          if (!offresExistantes.includes(cleDoublon)) {
            
            // LA MAGIE : On fabrique un lien Google Jobs intelligent qui pointe sur cette offre
            const motsCles = encodeURIComponent(poste + " " + entreprise + " " + lieu);
            const lienIntelligent = "https://www.google.com/search?q=" + motsCles + "&ibp=htl;jobs";

            const idOffre = "GO-" + Date.now() + "-" + Math.floor(Math.random() * 100);
            
            // On range tout proprement dans les bonnes colonnes
            sheet.appendRow(_sansFormule_(_sansBalises_([
              idOffre, 
              lienIntelligent, // La colonne URL
              new Date(), 
              plateforme, 
              entreprise, 
              lieu, "", "", "", "À qualifier", "", "", "", "Non partagée", 
              poste, // Colonne O
              _typeContratAspire_(clsGo),
              "Alerte Google"
            ])));
            
            offresExistantes.push(cleDoublon);
            nbNouveautes++;
          }
        }
      }
    });
  });

  console.log("--- TERMINÉ : " + nbNouveautes + " nouvelles offres ajoutées ---");
}

// FT_CLIENT_ID / FT_CLIENT_SECRET : dans _secrets.gs (jamais publié)

function getFranceTravailToken_() {
  const url = "https://entreprise.francetravail.fr/connexion/oauth2/access_token?realm=%2Fpartenaire";
  const payload = { 
    "grant_type": "client_credentials", 
    "client_id": FT_CLIENT_ID, 
    "client_secret": FT_CLIENT_SECRET, 
    "scope": "api_offresdemploiv2 o2dsoffre" // Scope corrigé
  };
  
  const options = { 
    "method": "post", 
    "contentType": "application/x-www-form-urlencoded", 
    "payload": Object.keys(payload).map(k => k + '=' + encodeURIComponent(payload[k])).join('&'),
    "muteHttpExceptions": true
  };
  
  const response = UrlFetchApp.fetch(url, options);
  const json = JSON.parse(response.getContentText());
  
  if (json.error) {
    throw new Error("Erreur France Travail : " + json.error_description);
  }
  
  return json.access_token;
}

// --- 3. LA FONCTION PRINCIPALE D'ASPIRATION ---
function aspirerFranceTravail() {
  const ss = SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ");
  const sheet = getSheetSafe_(ss, "OFFRES");
  const token = getFranceTravailToken_();

  // Recherches = mots-clés × (alternance, apprentissage) × communes (Marseille 13055, Aix 13001, +20 km).
  // « secretaire » couvre aussi secrétaire médicale / dentaire / juridique (recherche plein texte).
  const MOTS_CLES = ["comptabilite", "comptable", "paie", "gestion administrative",
                     "association", "mode", "vendeur", "vendeuse", "accueil", "secretaire", "charge de recrutement", "ressources humaines"];
  const recherches = [];
  ["13055", "13001"].forEach(commune => MOTS_CLES.forEach(mc => ["alternance", "apprentissage"].forEach(type => {
    recherches.push("https://api.francetravail.io/partenaire/offresdemploi/v2/offres/search?motsCles=" + encodeURIComponent(mc + " " + type).replace(/%20/g, "+") + "&commune=" + commune + "&distance=20");
  })));
  // Uniquement des postes d'alternants ou de stagiaires
  const estAlternanceOuStage = job => job.alternance === true ||
    /apprenti|professionnalisation|alternan|stage|stagiaire/i.test([job.natureContrat, job.typeContratLibelle, job.typeContrat, job.intitule].join(" "));

  // On récupère les URLs (et le couple poste+entreprise) déjà présents pour éviter les doublons
  const dataExistante = sheet.getDataRange().getValues();
  const urlsExistantes = dataExistante.map(r => String(r[1]));
  const clesExistantes = dataExistante.map(r => _cleOffreActive_(r).toLowerCase().replace(/\s+/g, ''));
  let nbHorsAlternance = 0;

  let totalAjoutees = 0;
  const now = new Date();
  const dateExp = new Date();
  dateExp.setDate(now.getDate() + 15);

  recherches.forEach(url => {
    Utilities.sleep(150); // limite de débit de l'API France Travail
    const res = UrlFetchApp.fetch(url, { headers: { "Authorization": "Bearer " + token }, "muteHttpExceptions": true });

    if (res.getResponseCode() === 200 || res.getResponseCode() === 206) {
      const json = JSON.parse(res.getContentText());
      const resultats = json.resultats;

      if (resultats && resultats.length > 0) {
        Logger.log("Trouvé " + resultats.length + " offres pour : " + url);

        resultats.forEach(job => {
          if (!job.origineOffre || !job.origineOffre.urlOrigine) return;
          if (!estAlternanceOuStage(job)) { nbHorsAlternance++; return; }
          // France Travail signale l'alternance (job.alternance / nature du contrat) : sinon on vérifie l'intitulé
          const natFt = [job.natureContrat, job.typeContratLibelle].join(" ");
          const clsFt = job.alternance === true || /apprenti|professionnalisation/i.test(natFt)
            ? { code: "alternance" } : _classerContratOffre_("X-", "France Travail", job.intitule, natFt, "");
          if (clsFt.code === "non" || clsFt.code === "inconnu") { nbHorsAlternance++; return; }
          const cle = (String(job.intitule || "") + String(job.entreprise ? job.entreprise.nom : "Anonyme")).toLowerCase().replace(/\s+/g, '');
          // Vérification doublon par URL et par poste + entreprise (une offre remonte sur plusieurs mots-clés)
          if (!urlsExistantes.includes(job.origineOffre.urlOrigine) && !clesExistantes.includes(cle)) {
            clesExistantes.push(cle);
            
            sheet.appendRow(_sansFormule_(_sansBalises_([
              "FT-" + job.id,           // A : ID
              job.origineOffre.urlOrigine, // B : URL
              now,                      // C : Date Parution
              "France Travail",         // D : Plateforme
              job.entreprise ? job.entreprise.nom : "Anonyme", // E : Entreprise
              "", "", "", "",           // F à I : Vides
              "À qualifier",            // J : Statut
              "", "", "", "",           // K à N : Vides
              job.intitule,             // O : Poste
              (clsFt.code === "stage" ? "Stage" : "Alternance") + " — " + (job.natureContrat || job.typeContratLibelle || ""), // P : Type
              String(job.description || "").slice(0, 500) + "...", // Q : Missions
              dateExp                   // R : Date Expiration J+15
            ])));
            
            urlsExistantes.push(job.origineOffre.urlOrigine);
            totalAjoutees++;
          }
        });
      } else {
        Logger.log("Aucune nouvelle offre sur cette URL.");
      }
    } else {
      Logger.log("Erreur sur l'URL : " + url + " (Code : " + res.getResponseCode() + ")");
    }
  });

  Logger.log("=== FIN : " + totalAjoutees + " offres ajoutées au total (" + nbHorsAlternance + " écartées : ni alternance ni stage) ===");
  try { logAction_("Système", "Auto", "Action", "Offres — aspiration", "France Travail", totalAjoutees + " offre(s) ajoutée(s) sur " + recherches.length + " recherches (" + nbHorsAlternance + " écartées hors alternance/stage)"); } catch (eLog) {}
}

function aspirerLaBonneAlternance() {
  const ss = SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ");
  const sheet = getSheetSafe_(ss, "OFFRES");

  // Endpoint v1 public (pas de clé API requise) — sources=matcha,peJob pour exclure les formations
  // Codes ROME : compta/gestion (M1203, M1206, M1604, M1605) + vente & mode (D1106 vente alimentaire,
  // D1211 sport, D1212 maison/déco, D1214 habillement-accessoires), accueil (M1601), secrétariat (M1607),
  // secrétariat médical (M1609), RH/recrutement (M1501, M1502), animation associative (G1202, K1206).
  const ROMES = "M1203,M1206,M1604,M1605,D1106,D1211,D1212,D1214,M1601,M1607,M1609,M1501,M1502,G1202,K1206";
  const apiUrl = "https://labonnealternance.apprentissage.beta.gouv.fr/api/v1/jobsEtFormations?romes=" + ROMES + "&insee=13055&latitude=43.296482&longitude=5.36978&radius=30&sources=matcha,peJob&caller=crm_hecg";

  const response = UrlFetchApp.fetch(apiUrl, { muteHttpExceptions: true });

  if (response.getResponseCode() !== 200) {
    Logger.log("Erreur LBA (" + response.getResponseCode() + ") : " + response.getContentText().slice(0, 300));
    return;
  }

  const json = JSON.parse(response.getContentText());
  const jobsBlock = json.jobs || {};

  // Anti-doublon : on charge URL (col B) et clé Poste+Entreprise (col O+E) existants
  const dataExistante = sheet.getDataRange().getValues();
  const urlsExistantes = dataExistante.map(r => String(r[1]).toLowerCase().trim());
  const clesExistantes = dataExistante.map(r => _cleOffreActive_(r).toLowerCase().replace(/\s+/g, ''));

  let totalAjoutees = 0;

  // Les deux sources : matchas (offres LBA directes) + peJobs (France Travail via LBA)
  const tableaux = [
    (jobsBlock.matchas && jobsBlock.matchas.results) ? jobsBlock.matchas.results : [],
    (jobsBlock.peJobs  && jobsBlock.peJobs.results)  ? jobsBlock.peJobs.results  : []
  ];

  tableaux.forEach(tableau => {
    tableau.forEach(job => {
      const id         = job.id || "";
      const url        = (job.contact && job.contact.url) ? job.contact.url : "";
      const entreprise = (job.company && job.company.name) ? job.company.name : "";
      const lieu       = (job.place   && job.place.city)   ? job.place.city   : "";
      const poste      = job.title || "";

      if (!poste || !url) return;

      const urlNorm    = url.toLowerCase().trim();
      const cleDoublon = (poste + entreprise).toLowerCase().replace(/\s+/g, '');

      if (urlsExistantes.includes(urlNorm) || clesExistantes.includes(cleDoublon)) return;

      sheet.appendRow(_sansFormule_(_sansBalises_([
        "LBA-" + id,               // A  : ID
        url,                       // B  : URL
        new Date(),                // C  : Date d'aspiration
        "La Bonne Alternance",     // D  : Plateforme
        entreprise,                // E  : Entreprise
        lieu,                      // F  : Lieu
        "", "", "",                // G, H, I
        "À qualifier",             // J  : Statut
        "", "", "",                // K, L, M
        "Non partagée",            // N  : Partage
        poste,                     // O  : Poste
        "Alternance",              // P  : Type de contrat
        "",                        // Q  : Description (vide)
        calculerDateExpiration_(15) // R  : Date expiration J+15
      ])));

      urlsExistantes.push(urlNorm);
      clesExistantes.push(cleDoublon);
      totalAjoutees++;
    });
  });

  Logger.log("=== LBA : " + totalAjoutees + " offres ajoutées au total ===");
}

var _offresEcartees_ = []; // offres repérées mais non importées car ce ne sont pas des alternances
function toutAspirer() {
  console.log("🚀 Lancement de l'aspiration globale...");
  _offresEcartees_ = [];

  try {
    aspirerFranceTravail();
  } catch(e) { console.error("Erreur France Travail : " + e.message); }

  try {
    aspirerLaBonneAlternance();
  } catch(e) { console.error("Erreur La Bonne Alternance : " + e.message); }
  
  try {
    aspirerLinkedIn();
  } catch(e) { console.error("Erreur LinkedIn : " + e.message); }

  try {
    AspirerOffresGmail();
  } catch(e) { console.error("Erreur MMOK GOOGLE ALERTES : " + e.message); }
  
  try {
    aspirerGoogleAlerts();
  } catch(e) { console.error("Erreur Google Alerts : " + e.message); }

  try {
    aspirerHelloWork();
  } catch(e) { console.error("Erreur HelloWork : " + e.message); }

  try {
    aspirerHelloWorkRecherche();
  } catch(e) { console.error("Erreur HelloWork recherche : " + e.message); }

  try {
    aspirerMissionsGmail();
  } catch(e) { console.error("Erreur Missions Gmail : " + e.message); }

  try {
    nettoyerOffresPerimees();
  } catch(e) { console.error("Erreur obsolescence offres : " + e.message); }

  if (_offresEcartees_.length) {
    try { logAction_("Système", "Auto", "Action", "Offres — aspiration (hors alternance écartées)", "Aspiration", _offresEcartees_.length + " offre(s) non importée(s) car ce ne sont pas des alternances : " + _offresEcartees_.slice(0, 40).join(" · ")); } catch (eL) {}
  }
  console.log("🏁 Fin de l'aspiration globale (" + _offresEcartees_.length + " offres hors alternance écartées).");
}

// --- OUTIL : NETTOYEUR D'URL ---
function nettoyerURL_(url) {
  if (!url) return "";
  return url.split('?')[0].split('#')[0].trim();
}

function envoyerBilanOffres() {
  const ss = SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ");
  const sheet = ss.getSheetByName("OFFRES") || getSheetSafe_(ss, "OFFRES");
  const data = sheet.getDataRange().getValues();
  
  let nbAQualifier = 0;
  let nbNonPartages = 0;
  
  for (let i = 1; i < data.length; i++) {
    let qualite = String(data[i][9]).toLowerCase().trim();  // Colonne J : Qualité (Vérifiée, À qualifier, Obsolète)
    let etat    = String(data[i][13]).toLowerCase().trim(); // Colonne N : Etat (Partagée, Non partagée)

    // On ignore les offres obsolètes
    if (!qualite.includes("obsolete")) {

      // Offres à qualifier
      if (qualite.includes("qualifier") || qualite === "") {
        nbAQualifier++;
      }

      // Offres non partagées — uniquement les offres vérifiées (exclure "À qualifier" et "Obsolète")
      if ((qualite.includes("vérifiée") || qualite.includes("verifiee")) && (etat.includes("non") || etat === "")) {
        nbNonPartages++;
      }
    }
  }

  const message = "Bonjour l'équipe,\n\nVoici le point actuel sur votre Bourse aux Offres HECG :\n\n" +
                  "" + nbAQualifier + " offres sont en attente d'être qualifiées.\n" +
                  " " + nbNonPartages + " offres vérifiées n'ont pas encore été partagées aux étudiants.\n\n" +
                  "Connectez-vous sur votre interface pour les traiter.\n\n" +
                  "Passez une excellente journée !";

  const sujet = "Point sur vos offres HECG";
  GmailApp.sendEmail("polepedagogique@hecg.fr", sujet, message);
  try {
    logMailDetail_(ss, {
      auteur: "Système (CRON)",
      categorie: "Rapport journalier",
      sousCat: "Point sur vos offres",
      objet: sujet,
      destinataires: ["polepedagogique@hecg.fr"],
      corps: message,
      sourceId: "BILAN-OFFRES-" + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd")
    });
  } catch(eLog) { Logger.log("Erreur logMailDetail_ bilan offres : " + eLog.toString()); }
}

// --- NETTOYEUR AUTOMATIQUE : OFFRES EXPIRÉES ---
function verifierExpirationOffres() {
  const ss = SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ");
  const sheet = ss.getSheetByName("OFFRES") || getSheetSafe_(ss, "OFFRES");
  const data = sheet.getDataRange().getValues();
  const now = new Date();
  
  let nbNettoyees = 0;

  // On boucle sur toutes les lignes (en ignorant la ligne 1 des titres)
  for (let i = 1; i < data.length; i++) {
    let qualiteActuelle = String(data[i][9]).toLowerCase().trim(); // Colonne J (Index 9)
    let dateExpiration = data[i][17]; // Colonne R (Index 17)

    // Si l'offre n'est pas déjà obsolète ou pourvue...
    if (!qualiteActuelle.includes("obsolète") && !qualiteActuelle.includes("obsolete") && !qualiteActuelle.includes("pourvue")) {
      
      // On vérifie que la case R contient bien une date valide
      if (dateExpiration instanceof Date && !isNaN(dateExpiration)) {
        
        // Si la date d'expiration est plus vieille que la date de maintenant
        if (dateExpiration < now) {
          // On écrit "Obsolète" dans la Colonne J (10ème colonne pour le setValue)
          sheet.getRange(i + 1, 10).setValue("Obsolète");
          nbNettoyees++;
        }
      }
    }
  }
  
  Logger.log("Nettoyage terminé : " + nbNettoyees + " offre(s) expirée(s).");
}

// ==========================================
// GESTION DE LA CAMPAGNE RELANCE HEBDO
// ==========================================

// 1. Lire le modèle (ou charger celui par défaut)
function handleGetTemplateRelance_(p, ss) {
  let template = PropertiesService.getScriptProperties().getProperty("TEMPLATE_RELANCE");
  
  // Si c'est la première fois, on met un template par défaut (le vôtre)
  if (!template) {
    template = `<!DOCTYPE html><html lang="fr"><head><meta charset="UTF-8"></head><body style="background:#001a38; color:white; padding:20px; font-family:Arial;">
      <h2 style="color:#FF7A00;">Bonjour {{PRENOM}},</h2>
      <p>Tu as {{NB_OFFRES}} offre(s) en attente :</p>
      {{INSERER_VOS_OFFRES_ICI}}
      <p>Contacte ton référent : polepedagogique@hecg.fr</p>
    </body></html>`;
  }
  return createJsonResponse_({ success: true, template: template });
}

// 2. Sauvegarder le modèle
function handleSaveTemplateRelance_(p, ss) {
  PropertiesService.getScriptProperties().setProperty("TEMPLATE_RELANCE", p.template);
  return createJsonResponse_({ success: true, message: "Modèle HTML sauvegardé avec succès !" });
}

// 3. Tester le modèle (Envoi d'un faux mail)
function handleTestTemplateRelance_(p, ss) {
  let template = PropertiesService.getScriptProperties().getProperty("TEMPLATE_RELANCE") || "Erreur : Aucun modèle.";
  
  // On remplace par des fausses données pour le test
  let htmlTest = template
    .replace("{{PRENOM}}", "Étudiant Test")
    .replace("{{NB_OFFRES}}", "2")
    .replace("{{INSERER_VOS_OFFRES_ICI}}", `
      <div style="border-left: 4px solid #FF7A00; padding:10px; margin-bottom:10px;">
        <strong>Assistant Comptable (F/H)</strong><br>🏢 Boîte Test SARL
      </div>
    `);
    
  try {
    GmailApp.sendEmail(p.email, "TEST - Relance Alternance", "", { htmlBody: htmlTest });
    return createJsonResponse_({ success: true, message: "Email de test envoyé à " + p.email });
  } catch(e) {
    return createJsonResponse_({ success: false, message: "Erreur d'envoi : " + e.toString() });
  }
}

// --- RELANCE HEBDOMADAIRE DES ÉTUDIANTS ---
// ==========================================
// RELANCE HEBDOMADAIRE NOMINATIVE — PRÉINSCRITS EN RECHERCHE
// ==========================================

// ==========================================
// RELANCE HEBDO — CRON + HANDLERS + CONFIG
// ==========================================

function envoyerRelanceHebdomadaire() {
  const ss    = SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ");
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty("RELANCE_ENABLED") === "false") {
    Logger.log("Relance hebdo suspendue — aucun envoi.");
    return;
  }
  const result = _doRelanceHebdo_(ss, "Système (CRON)", false);
  props.setProperty("RELANCE_LAST_RUN", new Date().toISOString());
  logExecutionAuto_(ss, "envoyerRelanceHebdomadaire", result.nbMailsEnvoyes, result.nbIgnores, result.nbErreurs, result.erreurDetails.join(" | "));
  Logger.log("Relances terminées : " + result.nbMailsEnvoyes + " mail(s), " + result.nbIgnores + " ignoré(s), " + result.nbErreurs + " erreur(s).");
}

function handleSendRelanceHebdo_(p, ss) {
  if (!p.vieScRole || p.vieScRole !== "Super-admin") return createJsonResponse_({ success: false, message: "Accès réservé au Super-admin." });
  try {
    const auteur = p.emailAuteur || p.idAuteur || "Super-admin";
    const result = _doRelanceHebdo_(ss, auteur, false);
    PropertiesService.getScriptProperties().setProperty("RELANCE_LAST_RUN", new Date().toISOString());
    return createJsonResponse_({ success: true, nbMailsEnvoyes: result.nbMailsEnvoyes, nbIgnores: result.nbIgnores, nbErreurs: result.nbErreurs, message: result.nbMailsEnvoyes + " mail(s) envoyé(s), " + result.nbIgnores + " ignoré(s)." });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handlePreviewRelanceHebdo_(p, ss) {
  if (!p.vieScRole || p.vieScRole !== "Super-admin") return createJsonResponse_({ success: false, message: "Accès réservé au Super-admin." });
  try {
    const result = _doRelanceHebdo_(ss, "", true);
    return createJsonResponse_({ success: true, data: result.preview });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleSendOneRelance_(p, ss) {
  if (!p.vieScRole || p.vieScRole !== "Super-admin") return createJsonResponse_({ success: false, message: "Accès réservé au Super-admin." });
  try {
    const mailDest = String(p.mailDest || "").trim();
    const sujet    = String(p.sujet    || "Relance alternance HECG").trim();
    const htmlBody = String(p.htmlBody || "");
    if (!mailDest.includes("@")) return createJsonResponse_({ success: false, message: "Email invalide." });
    if (!htmlBody)               return createJsonResponse_({ success: false, message: "Corps vide." });
    GmailApp.sendEmail(mailDest, sujet, "", { htmlBody: htmlBody, from: SENDER_EMAIL, cc: POLE_PEDA_EMAIL });   // pôle pédagogique en copie des relances
    try { logMailDetail_(ss, { auteur: p.emailAuteur || "Super-admin", categorie: "Relance auto", sousCat: "Relance hebdo Préinscrit (individuelle)", objet: sujet, destinataires: [mailDest], corps: String(p.nomEtu || "") + " — envoi individuel", sourceId: "RELANCE-" + String(p.idEtu || "") + "-" + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd") }); } catch(eLog) {}
    return createJsonResponse_({ success: true });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleGetRelanceConfig_(p, ss) {
  if (!p.vieScRole || p.vieScRole !== "Super-admin") return createJsonResponse_({ success: false, message: "Accès réservé." });
  try {
    const props   = PropertiesService.getScriptProperties();
    const enabled = props.getProperty("RELANCE_ENABLED") !== "false";
    const lastRun = props.getProperty("RELANCE_LAST_RUN") || null;
    const nextRun = _getNextMondayAt830();
    let filters   = {};
    try { filters = JSON.parse(props.getProperty("RELANCE_FILTERS_JSON") || "{}"); } catch(e) {}
    const triggerInstalled = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === "envoyerRelanceHebdomadaire");
    return createJsonResponse_({ success: true, enabled: enabled, lastRun: lastRun, nextRun: nextRun, filters: filters, triggerInstalled: triggerInstalled });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleInstallRelanceTrigger_(p, ss) {
  if (!p.vieScRole || p.vieScRole !== "Super-admin") return createJsonResponse_({ success: false, message: "Accès réservé au Super-admin." });
  try {
    // Supprimer les éventuels doublons
    ScriptApp.getProjectTriggers().forEach(function(t) {
      if (t.getHandlerFunction() === "envoyerRelanceHebdomadaire") ScriptApp.deleteTrigger(t);
    });
    // Créer le trigger : chaque lundi entre 8h et 9h (Apps Script ne garantit pas les minutes)
    ScriptApp.newTrigger("envoyerRelanceHebdomadaire")
      .timeBased()
      .onWeekDay(ScriptApp.WeekDay.MONDAY)
      .atHour(8)
      .create();
    return createJsonResponse_({ success: true, message: "Trigger installé : envoi automatique chaque lundi entre 8h et 9h." });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function _getNextMondayAt830() {
  var tz  = Session.getScriptTimeZone();
  var now = new Date();
  var dow = parseInt(Utilities.formatDate(now, tz, "u")); // 1=Lun … 7=Dim (ISO)
  var h   = parseInt(Utilities.formatDate(now, tz, "H"));
  var mn  = parseInt(Utilities.formatDate(now, tz, "m"));
  // Jours à ajouter pour atteindre le prochain lundi 8h30
  var add = (dow === 1)
    ? ((h < 8 || (h === 8 && mn < 30)) ? 0 : 7) // lundi : ce matin si avant 8h30, sinon +7
    : (8 - dow) % 7;                               // mardi(2)→6, mer(3)→5, …, dim(7)→1
  var next    = new Date(now.getTime() + add * 86400000);
  var datePart = Utilities.formatDate(next, tz, "yyyy-MM-dd");
  var tzRaw    = Utilities.formatDate(now, tz, "Z");          // "+0200"
  var tzIso    = tzRaw.substring(0, 3) + ":" + tzRaw.substring(3); // "+02:00"
  return datePart + "T08:30:00" + tzIso; // "2026-06-22T08:30:00+02:00"
}

function handleSaveRelanceConfig_(p, ss) {
  if (!p.vieScRole || p.vieScRole !== "Super-admin") return createJsonResponse_({ success: false, message: "Accès réservé." });
  try {
    const props = PropertiesService.getScriptProperties();
    if (typeof p.enabled !== "undefined") props.setProperty("RELANCE_ENABLED", p.enabled ? "true" : "false");
    if (p.filters) {
      const f = typeof p.filters === "string" ? JSON.parse(p.filters) : p.filters;
      props.setProperty("RELANCE_FILTERS_JSON", JSON.stringify(f));
    }
    return createJsonResponse_({ success: true });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// dryRun=true : génère HTMLs sans envoyer → result.preview[]
// dryRun=false : envoie + log → result.{nbMailsEnvoyes, nbIgnores, nbErreurs, erreurDetails}
function _doRelanceHebdo_(ss, auteur, dryRun) {
  // Filtres sauvegardés
  var filters = {};
  try { filters = JSON.parse(PropertiesService.getScriptProperties().getProperty("RELANCE_FILTERS_JSON") || "{}"); } catch(e) {}
  var fClasses = (filters.classes || []).map(function(s){ return s.trim().toLowerCase(); }).filter(Boolean);
  var fCampus  = (filters.campus  || []).map(function(s){ return s.trim().toLowerCase(); }).filter(Boolean);
  var fNoms    = (filters.noms    || []).map(function(s){ return s.trim().toLowerCase(); }).filter(Boolean);
  var fEmails  = (filters.emails  || []).map(function(s){ return s.trim().toLowerCase(); }).filter(Boolean);

  const dataEtu      = getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues();
  const dataOffres   = getSheetSafe_(ss, "OFFRES").getDataRange().getValues();
  const dataPartages = getSheetSafe_(ss, "PARTAGES").getDataRange().getValues();
  const dataPerso    = getPersonnelDataCached_(ss);

  // Index des référents
  const persoMap = {};
  for (let i = 1; i < dataPerso.length; i++) {
    const ref = String(dataPerso[i][0] || "").trim();
    if (!ref) continue;
    persoMap[ref] = { nom: String(dataPerso[i][1] || ""), prenom: String(dataPerso[i][2] || ""), mail: String(dataPerso[i][6] || "") };
  }

  // Index des offres : Qualité = col J (index 9). L'ancien code lisait la col N (État),
  // si bien que des offres obsolètes étaient annoncées dans le mail alors que le dossier les masquait.
  const offresQualiteMap = {};
  for (let i = 1; i < dataOffres.length; i++) {
    const idOffre = String(dataOffres[i][0] || "").trim();
    if (!idOffre) continue;
    offresQualiteMap[idOffre] = String(dataOffres[i][9] || "").trim();
  }

  // Comptage des offres ENCORE ACTIVES par étudiant (les offres obsolètes restent visibles
  // dans le dossier, marquées « expirées », mais ne sont pas annoncées comme disponibles)
  const idxEtuPartages = _indexEtudiantsPourPartages_(dataEtu);
  const nbPartagesParEtu = {};
  for (let i = 1; i < dataPartages.length; i++) {
    const idEtu   = _resoudreEtuPartage_(idxEtuPartages, dataPartages[i][0]);
    const idOffre = String(dataPartages[i][1] || "").trim();
    if (!idEtu || !idOffre) continue;
    if (!(idOffre in offresQualiteMap)) continue; // offre retirée
    const qualite = offresQualiteMap[idOffre];
    if (qualite === "Obsolète") continue;
    if (!nbPartagesParEtu[idEtu]) nbPartagesParEtu[idEtu] = {};
    nbPartagesParEtu[idEtu][idOffre] = true; // déduplique au cas où
  }

  const appUrl = "https://mokhtarimehdipro-bit.github.io/CRMHECG/";

  let nbMailsEnvoyes = 0, nbIgnores = 0, nbErreurs = 0;
  const erreurDetails = [], preview = [];

  for (let i = 1; i < dataEtu.length; i++) {
    const row       = dataEtu[i];
    const idEtu     = String(row[0]  || "").trim();
    const mdpEtu    = String(row[1]  || "").trim();
    const nomEtu    = String(row[2]  || "").trim();
    const prenomEtu = String(row[3]  || "").trim();
    const mailEtu   = String(row[4]  || "").trim();
    const refPerso  = String(row[7]  || "").trim();
    const statut    = String(row[13] || "").toLowerCase();
    const classeEtu = String(row[14] || "").trim();
    const typo      = String(row[20] || "").trim().toUpperCase();
    const campusEtu = String(row[22] || "").trim();

    // Cible stricte : PRÉINSCRIT + En recherche
    if (typo !== "PRÉINSCRIT" || !statut.includes("recherche") || !mailEtu.includes("@")) { nbIgnores++; continue; }

    // Filtres enregistrés
    if (fClasses.length && !fClasses.some(function(c){ return classeEtu.toLowerCase().includes(c); })) { nbIgnores++; continue; }
    if (fCampus.length  && !fCampus.some(function(c){ return campusEtu.toLowerCase().includes(c); })) { nbIgnores++; continue; }
    if (fNoms.length    && !fNoms.some(function(n){ return (prenomEtu + " " + nomEtu).toLowerCase().includes(n); })) { nbIgnores++; continue; }
    if (fEmails.length  && !fEmails.includes(mailEtu.toLowerCase())) { nbIgnores++; continue; }

    // Nombre d'offres distinctes partagées (identique au dossier étudiant)
    const nbOffres = nbPartagesParEtu[idEtu] ? Object.keys(nbPartagesParEtu[idEtu]).length : 0;
    if (nbOffres === 0) { nbIgnores++; continue; }

    const referent = (refPerso && persoMap[refPerso]) ? persoMap[refPerso] : null;
    const htmlBody = _buildRelanceHebdoHtml_(prenomEtu, nbOffres, referent, idEtu, mdpEtu, appUrl);
    const sujet    = "Relance hebdomadaire — " + nbOffres + " offre(s) partagee(s) disponibles dans votre espace";

    if (dryRun) {
      preview.push({ id: idEtu, nom: nomEtu, prenom: prenomEtu, mail: mailEtu, classe: classeEtu, campus: campusEtu, nbOffres: nbOffres, sujet: sujet, html: htmlBody });
      continue;
    }
    try {
      GmailApp.sendEmail(mailEtu, sujet, "", { htmlBody: htmlBody, from: SENDER_EMAIL, cc: POLE_PEDA_EMAIL });   // pôle pédagogique en copie des relances
      nbMailsEnvoyes++;
      try { logMailDetail_(ss, { auteur: auteur, categorie: "Relance auto", sousCat: "Relance hebdo Préinscrit", objet: sujet, destinataires: [mailEtu], corps: prenomEtu + " " + nomEtu + " (" + mailEtu + ") — " + nbOffres + " offre(s)", sourceId: "RELANCE-" + idEtu + "-" + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd") }); } catch(eLog) {}
    } catch(e) {
      nbErreurs++; erreurDetails.push(mailEtu + " -> " + e.toString());
      Logger.log("Erreur relance " + mailEtu + " : " + e.toString());
    }
  }
  return { nbMailsEnvoyes: nbMailsEnvoyes, nbIgnores: nbIgnores, nbErreurs: nbErreurs, erreurDetails: erreurDetails, preview: preview };
}

// Signature: (prenom, nbOffres, referent, idEtu, mdpEtu, appUrl)
function _buildRelanceHebdoHtml_(prenom, nbOffres, referent, idEtu, mdpEtu, appUrl) {
  // Bloc offres : quantitatif uniquement + renvoi vers espace étudiant
  var offresBloc = '<div style="background:rgba(255,255,255,0.06);padding:20px 24px;border-radius:12px;border-left:4px solid #FF7A00;text-align:center;">'
    + '<p style="color:#FF7A00;font-size:36px;font-weight:900;margin:0 0 4px 0;">' + nbOffres + '</p>'
    + '<p style="color:#ffffff;font-size:15px;font-weight:700;margin:0 0 10px 0;">offre(s) vous ont ete partagees</p>'
    + '<p style="color:#a8c4e8;font-size:13px;margin:0 0 16px 0;">Le detail complet (entreprises, postes, liens) est disponible dans votre espace etudiant.</p>'
    + (appUrl ? '<a href="' + appUrl + '" target="_blank" style="display:inline-block;background:#FF7A00;color:#fff;font-weight:bold;font-size:13px;padding:10px 22px;border-radius:8px;text-decoration:none;">Acceder a mon espace etudiant</a>' : '')
    + '</div>';

  // Bloc référent
  var referentHtml = "";
  if (referent && (referent.nom || referent.prenom)) {
    referentHtml = '<p style="color:#ffffff;font-size:15px;margin:4px 0;"><strong>' + (referent.prenom + " " + referent.nom).trim() + '</strong></p>';
    if (referent.mail) referentHtml += '<p style="color:#d1e3ff;font-size:14px;margin:4px 0;">Email : <a href="mailto:' + referent.mail + '" style="color:#FF7A00;">' + referent.mail + '</a></p>';
  } else {
    referentHtml = '<p style="color:#d1e3ff;font-size:14px;margin:4px 0;">Votre equipe : <a href="mailto:polepedagogique@hecg.fr" style="color:#FF7A00;">polepedagogique@hecg.fr</a></p>';
  }

  // Bloc credentials
  var credHtml = '<p style="color:#001a38;font-size:14px;margin:4px 0;">Identifiant : <strong>' + idEtu + '</strong></p>'
    + '<p style="color:#001a38;font-size:14px;margin:4px 0;">Mot de passe : <strong>' + mdpEtu + '</strong></p>'
    + (appUrl ? '<p style="color:#001a38;font-size:14px;margin:12px 0 0 0;"><a href="' + appUrl + '" target="_blank" style="color:#001a38;font-weight:bold;text-decoration:underline;">Acceder a mon espace etudiant</a></p>' : '');

  return '<!DOCTYPE html><html lang="fr"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width, initial-scale=1.0"></head>'
    + '<body style="margin:0;padding:0;background-color:#001a38;font-family:\'Segoe UI\',Arial,sans-serif;">'
    + '<table align="center" border="0" cellpadding="0" cellspacing="0" width="100%" style="background:linear-gradient(180deg,#004a99 0%,#001a38 100%);min-height:100vh;">'
    + '<tr><td align="center" style="padding:40px 10px;">'
    + '<table border="0" cellpadding="0" cellspacing="0" width="100%" style="max-width:600px;">'
    + '<tr><td align="center" style="padding-bottom:28px;"><a href="https://hecg.fr/" target="_blank"><img src="https://hecg.fr/wp-content/uploads/2025/03/LOGO-FORMAT-PNG-1-1.png" alt="Logo HECG" width="140" style="display:block;border:0;filter:brightness(0) invert(1);"></a></td></tr>'
    + '<tr><td align="center" style="padding:0 20px 6px 20px;"><h1 style="color:#ffffff;font-size:24px;font-weight:800;line-height:1.2;margin:0;letter-spacing:-0.5px;text-transform:uppercase;">Votre alternance HECG</h1><div style="width:40px;height:3px;background-color:#FF7A00;margin:12px auto;"></div></td></tr>'
    // Salutation : prénom uniquement
    + '<tr><td style="padding:0 20px 20px 20px;">'
    + '<p style="color:#d1e3ff;font-size:15px;margin:0 0 10px 0;">Bonjour <strong style="color:#ffffff;">' + prenom + '</strong>,</p>'
    + '<p style="color:#d1e3ff;font-size:15px;margin:0 0 10px 0;line-height:1.7;">Nous revenons vers vous dans le cadre de votre recherche d\'alternance. Des offres ont ete selectionnees pour vous et sont disponibles dans votre espace etudiant. Consultez-les et candidatez au plus vite !</p>'
    + '<p style="color:#a8c4e8;font-size:14px;margin:0;line-height:1.6;">Toute l\'equipe HECG se tient a votre disposition pour vous accompagner personnellement — n\'hesitez pas a contacter votre referent.</p>'
    + '</td></tr>'
    // Bloc offres quantitatif
    + '<tr><td style="padding:0 20px 0 20px;">' + offresBloc + '</td></tr>'
    // Conseils
    + '<tr><td style="padding:22px 20px 0 20px;">'
    + '<table border="0" cellpadding="0" cellspacing="0" width="100%" style="background-color:rgba(255,255,255,0.05);border:1px solid rgba(255,255,255,0.1);border-radius:16px;"><tr><td style="padding:22px;">'
    + '<p style="color:#FF7A00;font-weight:bold;margin:0 0 12px 0;font-size:13px;text-transform:uppercase;letter-spacing:1px;">Conseils HECG de la semaine</p>'
    + '<table border="0" cellpadding="0" cellspacing="0" width="100%">'
    + '<tr><td style="color:#ffffff;font-size:14px;padding-bottom:10px;line-height:1.5;"><strong style="color:#FF7A00;">CV :</strong> Assurez-vous qu\'il soit a jour et qu\'il mette en valeur votre parcours.</td></tr>'
    + '<tr><td style="color:#ffffff;font-size:14px;padding-bottom:10px;line-height:1.5;"><strong style="color:#FF7A00;">Visite terrain :</strong> Deplacez-vous en entreprise avec votre CV imprime. Le contact direct est tres apprecie.</td></tr>'
    + '<tr><td style="color:#ffffff;font-size:14px;padding-bottom:10px;line-height:1.5;"><strong style="color:#FF7A00;">LinkedIn :</strong> Interagissez avec les professionnels de votre secteur. Une connexion personnalisee ouvre des opportunites.</td></tr>'
    + '<tr><td style="color:#ffffff;font-size:14px;line-height:1.5;"><strong style="color:#FF7A00;">Relance :</strong> Sans reponse apres 7 jours, relancez poliment pour montrer votre determination.</td></tr>'
    + '</table></td></tr></table></td></tr>'
    // Référent
    + '<tr><td style="padding:18px 20px 0 20px;"><table border="0" cellpadding="0" cellspacing="0" width="100%" style="background-color:rgba(255,255,255,0.07);border:1px solid rgba(255,255,255,0.15);border-radius:14px;"><tr><td style="padding:20px;">'
    + '<p style="color:#FF7A00;font-weight:bold;margin:0 0 8px 0;font-size:13px;text-transform:uppercase;letter-spacing:1px;">Votre referent HECG</p>'
    + '<p style="color:#a8c4e8;font-size:13px;margin:0 0 8px 0;">N\'hesitez pas a le contacter pour un accompagnement personnalise (CV, entretien, strategie).</p>'
    + referentHtml + '</td></tr></table></td></tr>'
    // Credentials
    + '<tr><td style="padding:18px 20px 0 20px;"><table border="0" cellpadding="0" cellspacing="0" width="100%" style="background-color:#FF7A00;border-radius:14px;"><tr><td style="padding:20px;">'
    + '<p style="color:#001a38;font-weight:bold;margin:0 0 8px 0;font-size:13px;text-transform:uppercase;letter-spacing:1px;">Vos identifiants de connexion</p>'
    + credHtml + '</td></tr></table></td></tr>'
    // Footer
    + '<tr><td align="center" style="padding:32px 20px 26px 20px;">'
    + '<table border="0" cellpadding="0" cellspacing="0"><tr>'
    + '<td style="padding:0 10px;"><a href="https://linkedin.com/in/hecg-aix-marseille-a21232239" target="_blank"><img src="https://cdn-icons-png.flaticon.com/512/174/174857.png" alt="LinkedIn" width="22" style="filter:brightness(0) invert(1);"></a></td>'
    + '<td style="padding:0 10px;"><a href="https://www.instagram.com/hecgecole" target="_blank"><img src="https://cdn-icons-png.flaticon.com/512/174/174855.png" alt="Instagram" width="22" style="filter:brightness(0) invert(1);"></a></td>'
    + '<td style="padding:0 10px;"><a href="https://www.tiktok.com/@hecgmarseille" target="_blank"><img src="https://cdn-icons-png.flaticon.com/512/3046/3046121.png" alt="TikTok" width="22" style="filter:brightness(0) invert(1);"></a></td>'
    + '</tr></table>'
    + '<div style="margin-top:20px;color:#ffffff;font-size:11px;opacity:0.4;line-height:1.5;">HECG - Hautes Etudes de Comptabilite et de Gestion<br><a href="https://hecg.fr/" style="color:#ffffff;">www.hecg.fr</a></div>'
    + '</td></tr>'
    + '</table></td></tr></table></body></html>';
}

function forcerAutorisations() {
  SpreadsheetApp.getActiveSpreadsheet();
  try { DriveApp.getRootFolder(); } catch(e) {}
  try { GmailApp.getAliases(); } catch(e) {}
}

/**
 * Alerte automatique hebdomadaire ciblée (Préinscrits & Inscrits en recherche)
 * Envoyé chaque lundi à 10h à polepedagogique@hecg.fr
 */
function envoyerAlertesSuiviPeda() {
  try {
    const SPREADSHEET_ID = "1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ";
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheetEtu = getSheetSafe_(ss, "ETUDIANTS");
    const sheetNotes = getSheetSafe_(ss, "Carnet_route");
    
    const dataEtu = sheetEtu.getDataRange().getValues();
    const dataNotes = sheetNotes.getDataRange().getValues();
    const today = new Date();
    today.setHours(0, 0, 0, 0); // Normalisation à minuit pour éviter le drift du trigger
    
    // 1. Map des derniers échanges (Carnet de route)
    const mapDernierEchange = {};
    for (let i = 1; i < dataNotes.length; i++) {
      let id = String(dataNotes[i][0]).trim();
      let dateNote = new Date(dataNotes[i][2]);
      if (!mapDernierEchange[id] || dateNote > mapDernierEchange[id]) {
        mapDernierEchange[id] = dateNote;
      }
    }

    let listeAlerte7 = "";
    let listeAlerte30 = "";
    let count7 = 0;
    let count30 = 0;

    // 2. Scan des étudiants avec filtres stricts
    for (let j = 1; j < dataEtu.length; j++) {
      let id = String(dataEtu[j][0]).trim();
      let nom = dataEtu[j][2];
      let prenom = dataEtu[j][3];
      let statut = String(dataEtu[j][13]).toLowerCase(); // Colonne N
      let typo = String(dataEtu[j][20]).toLowerCase();   // Colonne U
      
      // FILTRE : Uniquement Préinscrits OU (Inscrits ET en recherche)
      // On exclut d'office Alternance, Initial, Prospects, Sorties.
      let estCible = (typo === "préinscrit") || (typo === "inscrit" && statut.includes("recherche"));
      
      if (!estCible) continue;

      let dernierContact = mapDernierEchange[id];
      let diffJours = 0;
      let texteJours = "";

      if (!dernierContact) {
        diffJours = 999; // Cas "Jamais contacté"
        texteJours = "Jamais contacté";
      } else {
        let diffMs = today - dernierContact;
        diffJours = Math.floor(diffMs / (1000 * 60 * 60 * 24));
        texteJours = diffJours + " jours";
      }

      let ligne = `<li><b>${nom.toUpperCase()} ${prenom}</b> : ${texteJours} sans échange</li>`;

      if (diffJours > 30) {
        listeAlerte30 += ligne;
        count30++;
      } else if (diffJours > 7) {
        listeAlerte7 += ligne;
        count7++;
      }
    }

    // 3. Construction du mail
    if (count7 === 0 && count30 === 0) return; // On n'envoie rien si tout est à jour

    let htmlBody = `
      <div style="font-family: 'Segoe UI', Arial, sans-serif; color: #333; line-height: 1.6;">
        <div style="background-color: #1A4E8A; color: white; padding: 20px; border-radius: 10px 10px 0 0;">
          <h1 style="margin: 0; font-size: 20px;"> Rapport de Suivi Pédagogique</h1>
          <p style="margin: 5px 0 0 0; opacity: 0.8;">Cible : Préinscrits & Inscrits en recherche d'entreprise</p>
        </div>
        
        <div style="padding: 20px; border: 1px solid #1A4E8A; border-top: none; border-radius: 0 0 10px 10px;">
          <p>Bonjour l'équipe,</p>
          <p>Voici les profils prioritaires qui nécessitent une relance immédiate au <b>${today.toLocaleDateString('fr-FR')}</b> :</p>
          
          <h3 style="color: #d9534f; border-bottom: 2px solid #d9534f; padding-bottom: 5px;"> URGENCE : +30 JOURS OU JAMAIS (${count30})</h3>
          <ul style="list-style-type: none; padding-left: 0;">${listeAlerte30 || "<li>Aucun profil.</li>"}</ul>

          <h3 style="color: #f0ad4e; border-bottom: 2px solid #f0ad4e; padding-bottom: 5px; margin-top: 30px;"> ALERTE : +7 JOURS SANS CONTACT (${count7})</h3>
          <ul style="list-style-type: none; padding-left: 0;">${listeAlerte7 || "<li>Aucun profil.</li>"}</ul>
          
          <p style="margin-top: 30px; font-size: 13px; color: #666;">
            <i>Note : Ce rapport exclut les étudiants déjà placés (Alternance), les Initiaux et les simples Prospects.</i>
          </p>
        </div>
      </div>
    `;

    let nbEnvoyes = 0;
    let erreurEnvoi = "";
    try {
      MailApp.sendEmail({
        to: "polepedagogique@hecg.fr",
        subject: "Alertes Suivi HECG : " + (count7 + count30) + " profils prioritaires",
        htmlBody: htmlBody
      });
      nbEnvoyes = 1;
      try { logMailDetail_(ss, { auteur: "Système (CRON)", categorie: "Alerte", sousCat: "Relance équipe hebdo — Suivi pédago", objet: "Alertes Suivi HECG : " + (count7 + count30) + " profils prioritaires", destinataires: ["polepedagogique@hecg.fr"], corps: "Rapport hebdo : " + count30 + " profils URGENCE (+30j), " + count7 + " profils ALERTE (+7j).", sourceId: "SUIVI-PEDA-" + new Date().toLocaleDateString('fr-FR') }); } catch(eLog) {}
    } catch (mailErr) {
      erreurEnvoi = mailErr.toString();
      console.error("Erreur envoi alerte suivi : " + erreurEnvoi);
    }

    logExecutionAuto_(ss, "envoyerAlertesSuiviPeda", nbEnvoyes, (count7 + count30), nbEnvoyes === 0 ? 1 : 0, erreurEnvoi);

  } catch (e) {
    console.error("Erreur alerte : " + e.toString());
    try {
      const ss2 = SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ");
      logExecutionAuto_(ss2, "envoyerAlertesSuiviPeda", 0, 0, 1, "CRASH global : " + e.toString());
    } catch(e2) {}
  }
}

// ==========================================
// NOTIFICATION EMAIL — ACTIONS CRITIQUES
// ==========================================
function notifierSuppression_(auteur, role, type, details) {
  try {
    const date = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm");
    const sujet = "⚠️ [HECG CRM] Suppression : " + type;
    const corps = `<div style="font-family:Arial,sans-serif;padding:20px;max-width:600px;border:2px solid #e74c3c;border-radius:12px;">
      <h2 style="color:#e74c3c;margin-top:0;">⚠️ Action de suppression détectée</h2>
      <table style="width:100%;border-collapse:collapse;">
        <tr><td style="padding:6px 0;color:#555;font-weight:bold;width:130px;">Type :</td><td style="padding:6px 0;color:#333;">${type}</td></tr>
        <tr><td style="padding:6px 0;color:#555;font-weight:bold;">Réalisée par :</td><td style="padding:6px 0;color:#333;">${auteur} (${role})</td></tr>
        <tr><td style="padding:6px 0;color:#555;font-weight:bold;">Date :</td><td style="padding:6px 0;color:#333;">${date}</td></tr>
        <tr><td style="padding:6px 0;color:#555;font-weight:bold;">Détail :</td><td style="padding:6px 0;color:#333;">${details}</td></tr>
      </table>
      <p style="margin-top:16px;font-size:11px;color:#999;">Ce message est automatique — CRM HECG.</p>
    </div>`;
    GmailApp.sendEmail("m.mokhtari@hecg.fr", sujet, "", { htmlBody: corps });
  } catch(eNotif) {
    console.error("Erreur envoi notification suppression : " + eNotif.toString());
  }
}

function logAction_(idAuteur, roleAuteur, typeAction, categorie, idCible, details) {
  try { __LOGS_REQ__++; } catch (eC) {}
  if (__SIMU__) return;   // simulation de profil : aucune trace au nom du membre
  try {
    // On récupère le classeur actif
    const ss = SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ");
    let sheetLog;
    
    try {
      sheetLog = getSheetSafe_(ss, "HISTORIQUE");
    } catch (e) {
      // Si la feuille n'existe pas, on l'arrête là pour éviter un crash
      console.error("La feuille HISTORIQUE est introuvable");
      return;
    }

    const idAction = "LOG-" + Date.now() + "-" + Math.floor(Math.random() * 1000);
    
    // On ajoute la ligne
    sheetLog.appendRow([
      idAction, 
      new Date(), 
      _sansFormule_(idAuteur || "Inconnu"), 
      _sansFormule_(roleAuteur || "N/A"), 
      typeAction, 
      categorie, 
      _sansFormule_(idCible || "-"), 
      _sansFormule_(details || "")
    ]);
    
  } catch (e) {
    console.error("Erreur critique dans logAction_ : " + e.toString());
  }
}

/**
 * Enregistre un e-mail sortant dans LOGS_MAILS_DETAIL.
 * @param {Object} ss - Spreadsheet
 * @param {Object} data - { auteur, categorie, sousCat, objet, destinataires[], corps, sourceId }
 */
function logMailDetail_(ss, data) {
  try {
    var sheet = ss.getSheetByName("LOGS_MAILS_DETAIL");
    if (!sheet) {
      sheet = ss.insertSheet("LOGS_MAILS_DETAIL");
      sheet.appendRow(["ID","Horodatage","Auteur","Categorie","Sous_Categorie","Objet","Nb_Destinataires","Destinataires","Apercu_Corps","Source_ID"]);
      sheet.setFrozenRows(1);
    }
    var emails = Array.isArray(data.destinataires) ? data.destinataires.filter(function(e){ return e && String(e).includes("@"); }) : [];
    var apercu = String(data.corps || "").replace(/<[^>]+>/g, " ").replace(/\s+/g, " ").trim().substring(0, 400);
    var id = "MAIL-" + Date.now() + "-" + Math.floor(Math.random() * 1000);
    sheet.appendRow([id, new Date(), data.auteur || "Système", data.categorie || "Autre", data.sousCat || "", data.objet || "", emails.length, emails.join(";"), apercu, data.sourceId || ""]);
    return id;
  } catch(e) { console.error("Erreur logMailDetail_ : " + e.toString()); return null; }
}

/**
 * Journal complet des e-mails sortants — réservé Super-admin Vie Scolaire.
 * Source principale : LOGS_MAILS_DETAIL. Fallback : LOGS_EMAILS (historique auto CRON).
 */
function handleGetMailsLog_(p, ss) {
  if (p.vieScRole !== "Super-admin") return createJsonResponse_({ success: false, message: "Accès réservé au Super-admin." });
  try {
    var entries = [];

    // ── 1. LOGS_MAILS_DETAIL (source principale) ─────────────────────────
    try {
      var wsD = ss.getSheetByName("LOGS_MAILS_DETAIL");
      if (wsD && wsD.getLastRow() > 1) {
        wsD.getDataRange().getValues().slice(1).forEach(function(r) {
          entries.push({
            id: String(r[0]), date: r[1], auteur: String(r[2] || ""),
            categorie: String(r[3] || ""), sousCat: String(r[4] || ""),
            objet: String(r[5] || ""), nbDest: Number(r[6] || 0),
            apercu: String(r[8] || "").substring(0, 120), sourceId: String(r[9] || ""),
            hasDetail: true
          });
        });
      }
    } catch(eD) {}

    // ── 2. HISTORIQUE (envois manuels historiques : campagnes + offres) ────────
    try {
      var wsH = ss.getSheetByName("HISTORIQUE");
      if (wsH && wsH.getLastRow() > 1) {
        // Éviter les doublons avec LOGS_MAILS_DETAIL (sourceId déjà présent)
        var detailSourceIds = new Set(entries.filter(function(e){ return e.hasDetail; }).map(function(e){ return e.sourceId; }).filter(Boolean));
        wsH.getDataRange().getValues().slice(1).forEach(function(r) {
          var typeAction = String(r[4] || "");
          var categorie  = String(r[5] || "");
          var details    = String(r[7] || "");
          var sourceId   = String(r[6] || "");
          var cat = null;
          if (typeAction === "Action" && categorie === "Campagne") cat = "Com & Événement";
          else if (typeAction === "Action" && categorie === "Offres" && details.includes("partagé")) cat = "Offre partagée";
          if (!cat) return;
          if (detailSourceIds.has(sourceId)) return; // Déjà dans LOGS_MAILS_DETAIL
          var nbMatch = details.match(/(\d+)\s+destinataire/);
          var objetParse = "";
          var objetParts = details.split("Objet:");
          if (objetParts[1]) {
            objetParse = objetParts[1].replace(/«\s*/,"").replace(/\s*».*/,"").trim();
          } else {
            objetParse = details.split("|")[0].replace(/^(Test|Envoi réel)\s*—\s*/,"").trim().substring(0,80);
          }
          entries.push({
            id: "HIST-" + String(r[0]), date: r[1], auteur: String(r[2] || ""),
            categorie: cat, sousCat: details.split("—")[0].trim().substring(0,40),
            objet: objetParse, nbDest: nbMatch ? parseInt(nbMatch[1]) : 0,
            apercu: details, sourceId: sourceId, hasDetail: false
          });
        });
      }
    } catch(eH) {}

    // ── 3. LOGS_EMAILS (relances auto CRON sans LOGS_MAILS_DETAIL) ───────────
    try {
      var wsL = ss.getSheetByName("LOGS_EMAILS");
      if (wsL && wsL.getLastRow() > 1) {
        wsL.getDataRange().getValues().slice(1).forEach(function(r) {
          var nbEnv = Number(r[3] || 0);
          entries.push({
            id: "LEMAIL-" + String(r[0]), date: r[1], auteur: "Système (Auto)",
            categorie: "Relance auto", sousCat: String(r[2] || ""),
            objet: String(r[2] || ""), nbDest: nbEnv,
            apercu: "Envoyés : " + nbEnv + " | Ignorés : " + (r[4]||0) + (Number(r[5]) > 0 ? " | Erreurs : " + r[5] : ""),
            sourceId: "", hasDetail: false
          });
        });
      }
    } catch(eL) {}

    entries.sort(function(a, b){ return new Date(b.date) - new Date(a.date); });

    // ── Filtres ──────────────────────────────────────────────────────────
    var dateDebut  = p.dateDebut ? new Date(p.dateDebut)              : null;
    var dateFin    = p.dateFin   ? new Date(p.dateFin + "T23:59:59") : null;
    var catFiltree = String(p.categorie || "");
    var recherche  = String(p.recherche  || "").toLowerCase();

    var filtered = entries.filter(function(e) {
      var d = new Date(e.date);
      if (dateDebut && d < dateDebut) return false;
      if (dateFin   && d > dateFin)   return false;
      if (catFiltree && !e.categorie.toLowerCase().includes(catFiltree.toLowerCase()) && !e.sousCat.toLowerCase().includes(catFiltree.toLowerCase())) return false;
      if (recherche && !e.objet.toLowerCase().includes(recherche)
                    && !e.auteur.toLowerCase().includes(recherche)
                    && !e.apercu.toLowerCase().includes(recherche)
                    && !e.sousCat.toLowerCase().includes(recherche)
                    && !e.sourceId.toLowerCase().includes(recherche)) return false;
      return true;
    });

    var stats = { total: filtered.length, campagne: 0, offre: 0, relance: 0, alerte: 0, echange: 0 };
    filtered.forEach(function(e) {
      var c = (e.categorie + " " + e.sousCat).toLowerCase();
      if (c.includes("événement") || c.includes("evenement") || c.includes("com &")) stats.campagne++;
      else if (c.includes("offre")) stats.offre++;
      else if (c.includes("relance")) stats.relance++;
      else if (c.includes("alerte")) stats.alerte++;
      else if (c.includes("échange") || c.includes("echange") || c.includes("carnet")) stats.echange++;
    });

    return createJsonResponse_({ success: true, data: filtered.slice(0, 500), stats: stats });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

/**
 * Retourne le détail complet d'un mail loggué (destinataires + aperçu corps).
 */
function handleGetMailDetail_(p, ss) {
  if (p.vieScRole !== "Super-admin") return createJsonResponse_({ success: false, message: "Accès réservé." });
  try {
    var id = String(p.id || "");
    var wsD = ss.getSheetByName("LOGS_MAILS_DETAIL");
    if (wsD && wsD.getLastRow() > 1) {
      var data = wsD.getDataRange().getValues();
      for (var i = 1; i < data.length; i++) {
        if (String(data[i][0]) === id) {
          var dest = String(data[i][7] || "");
          var emails = dest ? dest.split(";").map(function(e){ return e.trim(); }).filter(function(e){ return e; }) : [];
          return createJsonResponse_({ success: true, data: {
            id: String(data[i][0]), date: data[i][1],
            auteur: String(data[i][2] || ""), categorie: String(data[i][3] || ""),
            sousCat: String(data[i][4] || ""), objet: String(data[i][5] || ""),
            nbDest: Number(data[i][6] || 0), destinataires: emails,
            apercuCorps: String(data[i][8] || ""), sourceId: String(data[i][9] || "")
          }});
        }
      }
    }
    return createJsonResponse_({ success: false, message: "Entrée introuvable." });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

/**
 * Mouchard dédié aux exécutions automatiques (triggers CRON).
 * Écrit dans l'onglet LOGS_EMAILS (créé si absent).
 */
function logExecutionAuto_(ss, nomFonction, nbEnvoyes, nbIgnores, nbErreurs, detailErreurs) {
  try {
    let sheet;
    try {
      sheet = getSheetSafe_(ss, "LOGS_EMAILS");
    } catch (e) {
      sheet = ss.insertSheet("LOGS_EMAILS");
      sheet.appendRow(["ID", "Horodatage", "Fonction", "Nb Envoyés", "Nb Ignorés", "Nb Erreurs", "Détails Erreurs"]);
      sheet.setFrozenRows(1);
    }
    const id = "AUTO-" + Date.now();
    sheet.appendRow([id, new Date(), nomFonction, nbEnvoyes || 0, nbIgnores || 0, nbErreurs || 0, detailErreurs || ""]);
  } catch (e) {
    console.error("Impossible d'écrire dans LOGS_EMAILS : " + e.toString());
  }
}

/**
 * RÉCUPÉRATION DE L'HISTORIQUE — Réservé aux Administrateurs uniquement.
 */
function handleGetHistory_(p, ss) {
  // Accès réservé à une session Administrateur valide (jeton) : l'action n'est plus publique,
  // un simple roleAuteur:"Administrateur" dans la requête ne suffit plus.
  const sess = _validateSession_(ss, p.sessionToken);
  if (!sess || sess.role !== "Administrateur") {
    return createJsonResponse_({ success: false, message: "Accès refusé", sessionExpired: !sess });
  }

  // Fenêtre lue : par défaut les 60 derniers jours (p.depuis = "aaaa-mm-jj", "" ou "tout" = tout).
  // HISTORIQUE est en ordre chronologique (appendRow) : on lit d'abord la seule colonne Date
  // pour trouver la première ligne utile, puis uniquement les lignes de la fenêtre.
  // Format « compact » (p.format === "compact") : en-têtes une fois + lignes en tableaux.
  const tz = Session.getScriptTimeZone();
  let depuis = p.depuis === undefined ? Utilities.formatDate(new Date(Date.now() - 60 * 86400000), tz, "yyyy-MM-dd") : String(p.depuis || "");
  if (depuis === "tout") depuis = "";
  const compact = p.format === "compact";
  return getCachedJsonResponse_('history_v2_' + (compact ? 'c_' : 'o_') + (depuis || 'all'), 20, function() {
  try {
    const sheetLog = getSheetSafe_(ss, "HISTORIQUE");
    const lastRow = sheetLog.getLastRow(), lastCol = sheetLog.getLastColumn();
    if (lastRow <= 1) return createJsonResponse_({ success: true, logs: [], headers: [], rows: [], studentsMap: {}, personnelNames: [], depuis: depuis, total: 0 });
    const headers = sheetLog.getRange(1, 1, 1, lastCol).getValues()[0];

    let start = 2;
    if (depuis) {
      const seuil = new Date(depuis + "T00:00:00").getTime();
      const dates = sheetLog.getRange(2, 2, lastRow - 1, 1).getValues();
      const t = function(i) { const v = dates[i][0]; const x = v instanceof Date ? v.getTime() : new Date(v).getTime(); return isNaN(x) ? 0 : x; };
      // Recherche dichotomique de la première date >= seuil (ordre chronologique)
      let lo = 0, hi = dates.length;
      while (lo < hi) { const mid = (lo + hi) >> 1; if (t(mid) < seuil) lo = mid + 1; else hi = mid; }
      start = lo + 2;
    }
    const nb = lastRow - start + 1;
    const rows = nb > 0 ? sheetLog.getRange(start, 1, nb, lastCol).getValues().reverse() : [];
    // Dates en texte ISO court (plus léger que l'objet Date sérialisé)
    rows.forEach(function(r) { if (r[1] instanceof Date) r[1] = Utilities.formatDate(r[1], tz, "yyyy-MM-dd'T'HH:mm:ss"); });

    let logs = compact ? [] : rows.map(r => {
      let obj = {};
      headers.forEach((h, i) => obj[h] = r[i]);
      return obj;
    });


    // Map id étudiant → "Prénom Nom"
    const studentsMap = {};
    try {
      const dE = getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues();
      for (let i = 1; i < dE.length; i++) {
        if (!dE[i][0]) continue;
        const id = String(dE[i][0]).trim();
        const fullName = (String(dE[i][3] || "").trim() + " " + String(dE[i][2] || "").trim()).trim();
        if (id && fullName) studentsMap[id] = fullName;
      }
    } catch(eE) {}

    // Liste des noms du Personnel (format "Prénom Nom" identique aux logs)
    const personnelNames = [];
    try {
      const dP = getPersonnelDataCached_(ss);
      for (let i = 1; i < dP.length; i++) {
        if (!dP[i][0]) continue;
        const fullName = (String(dP[i][2] || "").trim() + " " + String(dP[i][1] || "").trim()).trim();
        if (fullName) personnelNames.push(fullName);
      }
    } catch(eP) {}

    const out = { success: true, studentsMap: studentsMap, personnelNames: personnelNames, depuis: depuis, total: lastRow - 1, charge: rows.length };
    if (compact) { out.headers = headers; out.rows = rows; } else out.logs = logs;
    return createJsonResponse_(out);
  } catch (e) {
    return createJsonResponse_({ success: false, message: e.toString() });
  }
  });
}


// ==========================================
// INDICATEURS CRM — BILAN JOURNALIER & HEBDO
// ==========================================

/**
 * Calcule tous les KPIs pour une période donnée.
 * dateDebut / dateFin au format "yyyy-MM-dd" (string) ou null pour tout.
 */
function computeIndicateurs_(ss, dateDebut, dateFin) {
  var debut = dateDebut ? new Date(dateDebut + 'T00:00:00') : null;
  var fin   = dateFin   ? new Date(dateFin   + 'T23:59:59') : null;

  // ── HISTORIQUE ────────────────────────────────────────────────────
  var shLog   = getSheetSafe_(ss, "HISTORIQUE");
  var dataLog = shLog.getDataRange().getValues();
  var hdrs    = dataLog[0];

  function col(keywords) {
    for (var ki = 0; ki < keywords.length; ki++) {
      var kw = keywords[ki];
      for (var hi = 0; hi < hdrs.length; hi++) {
        if (String(hdrs[hi]).toLowerCase().includes(kw)) return hi;
      }
    }
    return -1;
  }
  var iDate   = col(['date']);          if (iDate   < 0) iDate   = 1;
  var iAuteur = col(['auteur']);        if (iAuteur < 0) iAuteur = 2;
  var iRole   = col(['role','rôle']);   if (iRole   < 0) iRole   = 3;
  var iType   = col(['type','action']); if (iType   < 0) iType   = 4;
  var iCat    = col(['cat']);           if (iCat    < 0) iCat    = 5;
  var iCible  = col(['cible']);         if (iCible  < 0) iCible  = 6;
  var iDetail = col(['détail','detail']);if (iDetail < 0) iDetail = 7;

  // Personnel set
  var personnelSet = new Set();
  try {
    var dP = getPersonnelDataCached_(ss);
    for (var pi = 1; pi < dP.length; pi++) {
      if (!dP[pi][0]) continue;
      var pn = ((dP[pi][2] || "") + " " + (dP[pi][1] || "")).trim();
      if (pn) personnelSet.add(pn.toLowerCase());
    }
  } catch(e) {}

  // Étudiants map id → nom
  var dE = getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues();
  var studentsMap = {};
  for (var ei = 1; ei < dE.length; ei++) {
    if (!dE[ei][0]) continue;
    studentsMap[String(dE[ei][0]).trim()] = ((dE[ei][3] || "") + " " + (dE[ei][2] || "")).trim();
  }

  // Compteurs
  var totalActions = 0;
  var offresVerifiees = 0, notesCarnetEtu = 0, notesCarnetEnt = 0;
  var contactsEntCreated = 0, contactsEntDeleted = 0;
  var etuCreated = 0, etuDeleted = 0, infosModifiees = 0;
  var encadrantsCount = {}, etudiantsCount = {};

  // Détails par KPI
  var dTotal = [], dOffresVerif = [], dNotesEtu = [], dNotesEnt = [];
  var dContCreated = [], dContDeleted = [], dEtuCreated = [], dEtuDeleted = [], dInfosModif = [];

  function makeEntry(row) {
    var dv = row[iDate];
    var ds = dv ? new Date(dv).toLocaleString('fr-FR', {day:'2-digit',month:'2-digit',year:'numeric',hour:'2-digit',minute:'2-digit'}) : '-';
    return {
      date:      ds,
      auteur:    String(row[iAuteur] || "Inconnu"),
      role:      String(row[iRole]   || ""),
      type:      String(row[iType]   || ""),
      categorie: String(row[iCat]    || ""),
      cible:     String(row[iCible]  || ""),
      detail:    String(row[iDetail] || "")
    };
  }

  var STU_CATS = ['dossier étudiant','carnet de route','note étudiant','note etudiant'];

  dataLog.slice(1).forEach(function(row) {
    var dv = row[iDate];
    if (!dv) return;
    var ld = new Date(dv);
    if (isNaN(ld)) return;
    if (debut && ld < debut) return;
    if (fin   && ld > fin)   return;

    var type   = String(row[iType]   || "").toLowerCase();
    var cat    = String(row[iCat]    || "").toLowerCase();
    var auteur = String(row[iAuteur] || "Inconnu");
    var detail = String(row[iDetail] || "").toLowerCase();
    var cible  = String(row[iCible]  || "");
    var entry  = makeEntry(row);

    totalActions++;
    dTotal.push(entry);

    // Encadrants
    if (personnelSet.size === 0 || personnelSet.has(auteur.toLowerCase())) {
      encadrantsCount[auteur] = (encadrantsCount[auteur] || 0) + 1;
    }

    // Étudiants les plus actifs (via logs carnet/dossier)
    if (STU_CATS.some(function(c){ return cat.includes(c); }) && cible) {
      var nom = studentsMap[cible] || cible;
      etudiantsCount[nom] = (etudiantsCount[nom] || 0) + 1;
    }

    // Offres vérifiées (log)
    if (cat === "offres" && detail.includes("→ vérifiée")) {
      offresVerifiees++;
      dOffresVerif.push(entry);
    }

    // Notes carnet étudiants
    if (cat.includes("carnet de route") && type.includes("créat")) {
      notesCarnetEtu++;
      dNotesEtu.push(entry);
    }

    // Notes carnet entreprise
    if (cat.includes("note partenaire") && type.includes("créat")) {
      notesCarnetEnt++;
      dNotesEnt.push(entry);
    }

    // Contacts entreprises créés
    if ((cat === "entreprise" || cat === "contact") && type.includes("créat")) {
      contactsEntCreated++;
      dContCreated.push(entry);
    }

    // Contacts entreprises supprimés
    if ((cat === "entreprise" || cat === "contact") && type.includes("suppr")) {
      contactsEntDeleted++;
      dContDeleted.push(entry);
    }

    // Étudiants créés
    if (cat.includes("dossier étudiant") && type.includes("créat")) {
      etuCreated++;
      dEtuCreated.push(entry);
    }

    // Étudiants supprimés
    if (cat.includes("dossier étudiant") && type.includes("suppr")) {
      etuDeleted++;
      dEtuDeleted.push(entry);
    }

    // Infos modifiées (coordonnées)
    if (type.includes("modif") && (cat.includes("dossier étudiant") || cat === "contact" || cat === "entreprise")) {
      infosModifiees++;
      dInfosModif.push(entry);
    }
  });

  // Classements
  var encadrantsRanking = Object.keys(encadrantsCount)
    .map(function(n){ return { name: n, count: encadrantsCount[n] }; })
    .sort(function(a,b){ return b.count - a.count; });
  var etudiantsRanking = Object.keys(etudiantsCount)
    .map(function(n){ return { name: n, count: etudiantsCount[n] }; })
    .sort(function(a,b){ return b.count - a.count; });

  // ── OFFRES (état actuel, non filtré par date) ─────────────────────
  var offresAQualifier = 0;
  var dOffresAQualif = [];
  try {
    var dO = getSheetSafe_(ss, "OFFRES").getDataRange().getValues();
    for (var oi = 1; oi < dO.length; oi++) {
      if (!dO[oi][0]) continue;
      var qual = String(dO[oi][9] || "").trim();
      if (qual === "À qualifier" || qual === "A qualifier") {
        offresAQualifier++;
        dOffresAQualif.push({ id: dO[oi][0], poste: dO[oi][14] || '-', entreprise: dO[oi][4] || '-', ville: dO[oi][5] || '-' });
      }
    }
  } catch(e) {}

  // ── ÉTUDIANTS (état actuel, indicateurs statiques) ────────────────
  var dernierEchangeMap = {};
  try {
    var dC = getSheetSafe_(ss, "Carnet_route").getDataRange().getValues();
    for (var ci = 1; ci < dC.length; ci++) {
      var eId = String(dC[ci][0]);
      var de  = new Date(dC[ci][2]);
      if (!isNaN(de) && (!dernierEchangeMap[eId] || de > dernierEchangeMap[eId])) {
        dernierEchangeMap[eId] = de;
      }
    }
  } catch(e) {}

  var unMoisAvant = new Date(); unMoisAvant.setDate(unMoisAvant.getDate() - 30);

  var etuSansAlt = [], etuAvecAlt = [], etuCVNon = [], etuNonContact = [];

  for (var i = 1; i < dE.length; i++) {
    if (!dE[i][0]) continue;
    var id2    = String(dE[i][0]).trim();
    var nom2   = ((dE[i][3] || "") + " " + (dE[i][2] || "")).trim();
    var stat   = String(dE[i][13] || "");
    var classe = String(dE[i][14] || "");
    var fCV    = String(dE[i][15] || "Non");
    var typo   = String(dE[i][20] || "");
    var idEnt  = String(dE[i][11] || "").trim();
    var campus = String(dE[i][22] || "");

    // Normalisation : PRÉINSCRIT (avec accent) est la valeur réelle dans le Sheet
    var typoNorm = typo.toLowerCase().replace(/[éèêë]/g, 'e').trim();
    var actif      = (typoNorm === "preinscrit" || typoNorm === "inscrit");
    var enRecherche = stat.toLowerCase().trim() === "en recherche";

    if (actif && enRecherche && !idEnt)
      etuSansAlt.push({ id: id2, nom: nom2, classe: classe, campus: campus, statut: stat });

    if (actif && enRecherche && idEnt)
      etuAvecAlt.push({ id: id2, nom: nom2, classe: classe, campus: campus });

    if (actif && enRecherche && fCV !== "Oui")
      etuCVNon.push({ id: id2, nom: nom2, classe: classe, campus: campus });

    if (typoNorm === "preinscrit" && enRecherche) {
      var dc = dernierEchangeMap[id2];
      if (!dc || dc < unMoisAvant) {
        etuNonContact.push({ id: id2, nom: nom2, classe: classe, campus: campus,
          dernierContact: dc ? dc.toLocaleDateString('fr-FR') : 'Jamais' });
      }
    }
  }

  return {
    periode: { debut: dateDebut || 'tout', fin: dateFin || 'tout' },
    totalActions:       totalActions,
    offresVerifiees:    offresVerifiees,
    offresAQualifier:   offresAQualifier,
    notesCarnetEtu:     notesCarnetEtu,
    notesCarnetEnt:     notesCarnetEnt,
    contactsEntCreated: contactsEntCreated,
    contactsEntDeleted: contactsEntDeleted,
    etuCreated:         etuCreated,
    etuDeleted:         etuDeleted,
    infosModifiees:     infosModifiees,
    encadrantsRanking:  encadrantsRanking,
    etudiantsRanking:   etudiantsRanking,
    etuSansAlternance:        { count: etuSansAlt.length,    detail: etuSansAlt },
    etuAvecAlternance:        { count: etuAvecAlt.length,    detail: etuAvecAlt },
    etuCVNonFait:             { count: etuCVNon.length,      detail: etuCVNon },
    etuPreinscritNonContacte: { count: etuNonContact.length, detail: etuNonContact },
    details: {
      actions:          dTotal,
      offresVerif:      dOffresVerif,
      offresAQualifier: dOffresAQualif,
      notesEtu:         dNotesEtu,
      notesEnt:         dNotesEnt,
      contactsCreated:  dContCreated,
      contactsDeleted:  dContDeleted,
      etuCreated:       dEtuCreated,
      etuDeleted:       dEtuDeleted,
      infosModif:       dInfosModif
    }
  };
}

/**
 * KPIs additionnels propres au rapport hebdomadaire.
 */
function computeHebdoKPIs_(ss, lundi, dimanche) {
  // Offres : taux de transformation
  var dO = getSheetSafe_(ss, "OFFRES").getDataRange().getValues();
  var totalRecu = 0, totalVerif = 0, semRecu = 0, semVerif = 0;
  var lundiD = new Date(lundi); lundiD.setHours(0,0,0,0);
  var dimD   = new Date(dimanche); dimD.setHours(23,59,59,999);

  for (var oi = 1; oi < dO.length; oi++) {
    if (!dO[oi][0]) continue;
    var dOff  = new Date(dO[oi][2]);
    var qual  = String(dO[oi][9] || "").trim().toLowerCase().replace(/[éèêë]/g, 'e');
    // Seules les offres explicitement marquées "Vérifiée" en colonne J comptent
    var isVerif = (qual === "verifiee");
    totalRecu++;
    if (isVerif) totalVerif++;
    if (!isNaN(dOff) && dOff >= lundiD && dOff <= dimD) {
      semRecu++;
      if (isVerif) semVerif++;
    }
  }

  // Étudiants actifs en recherche par campus
  var dE = getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues();
  var actifsByCampus = {}, totalActifs = 0;
  for (var ei = 1; ei < dE.length; ei++) {
    if (!dE[ei][0]) continue;
    var stat    = String(dE[ei][13] || "").toLowerCase().trim();
    var typoH   = String(dE[ei][20] || "").toLowerCase().replace(/[éèêë]/g, 'e').trim();
    var campus  = String(dE[ei][22] || "Principal");
    if ((typoH === "preinscrit" || typoH === "inscrit") && stat === "en recherche") {
      totalActifs++;
      actifsByCampus[campus] = (actifsByCampus[campus] || 0) + 1;
    }
  }

  // Objectifs de la semaine
  var objTotal = 0, objAtteints = 0;
  try {
    var mondayStr = Utilities.formatDate(lundi, Session.getScriptTimeZone(), "yyyy-MM-dd");
    var wsObj = getOrCreateObjectifsSheet_(ss);
    var dObj  = wsObj.getDataRange().getValues();
    for (var oo = 1; oo < dObj.length; oo++) {
      var semO = fmtSheetDate_(dObj[oo][1]);
      if (semO === mondayStr) {
        objTotal++;
        if (normValide_(dObj[oo][8]) === "TRUE") objAtteints++;
      }
    }
  } catch(e) {}

  return {
    totalOffresRecu:          totalRecu,
    totalOffresVerif:         totalVerif,
    tauxTransfoTotal:         totalRecu > 0 ? Math.round(totalVerif / totalRecu * 100) : 0,
    semOffresRecu:            semRecu,
    semOffresVerif:           semVerif,
    tauxTransfoSemaine:       semRecu > 0 ? Math.round(semVerif / semRecu * 100) : 0,
    totalActifsEnRecherche:   totalActifs,
    actifsByCampus:           actifsByCampus,
    ratioOffresEtu:           totalActifs > 0 ? (totalVerif / totalActifs).toFixed(2) : "N/A",
    objTotal:                 objTotal,
    objAtteints:              objAtteints,
    tauxObjectifs:            objTotal > 0 ? Math.round(objAtteints / objTotal * 100) : 0
  };
}

function handleGetBilanJournalier_(p, ss) {
  if (p.roleAuteur !== "Administrateur") return createJsonResponse_({ success: false, message: "Accès refusé" });
  try {
    var tz    = Session.getScriptTimeZone();
    var today = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");
    var debut = p.dateDebut || today;
    var fin   = p.dateFin   || today;
    var data  = computeIndicateurs_(ss, debut, fin);
    return createJsonResponse_({ success: true, data: data });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleGetRapportHebdomadaire_(p, ss) {
  if (p.roleAuteur !== "Administrateur") return createJsonResponse_({ success: false, message: "Accès refusé" });
  try {
    var tz  = Session.getScriptTimeZone();
    var now = new Date();
    var dow = now.getDay();
    var diffL = (dow === 0) ? -6 : 1 - dow;
    var lundi = new Date(now); lundi.setDate(now.getDate() + diffL); lundi.setHours(0,0,0,0);
    var dim   = new Date(lundi); dim.setDate(lundi.getDate() + 6); dim.setHours(23,59,59,999);

    var debut = p.dateDebut || Utilities.formatDate(lundi, tz, "yyyy-MM-dd");
    var fin   = p.dateFin   || Utilities.formatDate(dim,   tz, "yyyy-MM-dd");

    var data  = computeIndicateurs_(ss, debut, fin);
    data.hebdo = computeHebdoKPIs_(ss, lundi, dim);
    return createJsonResponse_({ success: true, data: data });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// ── EMAILS AUTOMATIQUES ────────────────────────────────────────────

function sendBilanJournalierAuto() {
  try {
    var ss     = SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ");
    var tz     = Session.getScriptTimeZone();
    var today  = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");
    var todayFr= Utilities.formatDate(new Date(), tz, "dd/MM/yyyy");
    var data   = computeIndicateurs_(ss, today, today);
    var html   = buildBilanJournalierHTML_(data, todayFr);
    GmailApp.sendEmail("m.mokhtari@hecg.fr", "Bilan du jour HECG — " + todayFr, "",
      { htmlBody: html, name: "CRM HECG — Automatique", from: SENDER_EMAIL });
    logAction_("Système","Auto","Action","Bilan journalier","Mail","Bilan du " + todayFr + " envoyé");
  } catch(e) { Logger.log("Erreur sendBilanJournalierAuto : " + e.toString()); }
}

function sendRapportHebdomadaireAuto() {
  try {
    var ss  = SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ");
    var tz  = Session.getScriptTimeZone();
    var now = new Date();
    var dow = now.getDay();
    var diffL = (dow === 0) ? -6 : 1 - dow;
    var lundi = new Date(now); lundi.setDate(now.getDate() + diffL); lundi.setHours(0,0,0,0);
    var dim   = new Date(lundi); dim.setDate(lundi.getDate() + 6); dim.setHours(23,59,59,999);
    var lundiStr = Utilities.formatDate(lundi, tz, "dd/MM/yyyy");
    var dimStr   = Utilities.formatDate(dim,   tz, "dd/MM/yyyy");
    var debut    = Utilities.formatDate(lundi, tz, "yyyy-MM-dd");
    var fin      = Utilities.formatDate(dim,   tz, "yyyy-MM-dd");

    var data = computeIndicateurs_(ss, debut, fin);
    data.hebdo = computeHebdoKPIs_(ss, lundi, dim);
    var html = buildRapportHebdomadaireHTML_(data, lundiStr, dimStr);
    GmailApp.sendEmail("m.mokhtari@hecg.fr", "Rapport Hebdomadaire HECG — Semaine du " + lundiStr, "",
      { htmlBody: html, name: "CRM HECG — Automatique", from: SENDER_EMAIL });
    logAction_("Système","Auto","Action","Rapport hebdomadaire","Mail","Rapport semaine " + lundiStr + " → " + dimStr + " envoyé");
  } catch(e) { Logger.log("Erreur sendRapportHebdomadaireAuto : " + e.toString()); }
}

// ── BUILDERS EMAIL HTML ────────────────────────────────────────────

function _kpiRow_(label, value, color, bg) {
  return '<tr style="background:' + (bg||'#fff') + '"><td style="padding:9px 14px;font-size:13px">' + label + '</td>'
       + '<td style="padding:9px 14px;font-weight:800;font-size:17px;color:' + (color||'#1A4E8A') + '">' + value + '</td></tr>';
}

function _rankTable_(ranking, color) {
  if (!ranking || !ranking.length) return '<p style="color:#9ca3af;font-size:12px;font-style:italic">Aucune donnée</p>';
  return '<table style="width:100%;border-collapse:collapse">'
    + ranking.slice(0,5).map(function(e,i){
        return '<tr><td style="padding:4px 8px;font-weight:700;width:28px">' + (i+1) + '</td>'
             + '<td style="padding:4px 8px">' + e.name + '</td>'
             + '<td style="padding:4px 8px;font-weight:700;color:' + color + '">' + e.count + ' action' + (e.count>1?'s':'') + '</td></tr>';
      }).join('') + '</table>';
}

function buildBilanJournalierHTML_(data, dateStr) {
  var h = '<table style="width:100%;border-collapse:collapse">';
  return '<!DOCTYPE html><html><body style="font-family:Arial,sans-serif;max-width:680px;margin:auto;background:#f1f5f9;padding:24px">'
  + '<div style="background:#1A4E8A;color:#fff;padding:26px 30px;border-radius:12px 12px 0 0">'
  + '<h1 style="margin:0;font-size:21px">Bilan du jour — ' + dateStr + '</h1>'
  + '<p style="margin:6px 0 0;opacity:.8;font-size:12px">CRM HECG — Rapport automatique journalier (16h30)</p></div>'
  + '<div style="background:#fff;padding:24px 30px;border-radius:0 0 12px 12px;box-shadow:0 2px 10px rgba(0,0,0,.08)">'

  + '<h3 style="color:#1A4E8A;font-size:13px;text-transform:uppercase;border-bottom:2px solid #e2e8f0;padding-bottom:6px">Activite du jour</h3>'
  + h
  + _kpiRow_('Total actions', data.totalActions, '#1A4E8A', '#f8fafc')
  + _kpiRow_('Offres passees en verifiees', data.offresVerifiees, '#7c3aed')
  + _kpiRow_('Offres encore a qualifier (total actuel)', data.offresAQualifier, '#d97706', '#fffbeb')
  + _kpiRow_('Notes carnet etudiants', data.notesCarnetEtu, '#f59e0b')
  + _kpiRow_('Notes carnet entreprise', data.notesCarnetEnt, '#6366f1', '#f8fafc')
  + '</table>'

  + '<h3 style="color:#1A4E8A;font-size:13px;text-transform:uppercase;border-bottom:2px solid #e2e8f0;padding-bottom:6px;margin-top:18px">Contacts Entreprises</h3>'
  + h
  + _kpiRow_('Nouveaux contacts crees', data.contactsEntCreated, '#16a34a', '#f0fdf4')
  + _kpiRow_('Contacts supprimes', data.contactsEntDeleted, '#dc2626', '#fef2f2')
  + '</table>'

  + '<h3 style="color:#1A4E8A;font-size:13px;text-transform:uppercase;border-bottom:2px solid #e2e8f0;padding-bottom:6px;margin-top:18px">Etudiants</h3>'
  + h
  + _kpiRow_('Nouveaux etudiants crees', data.etuCreated, '#16a34a', '#f0fdf4')
  + _kpiRow_('Etudiants supprimes', data.etuDeleted, '#dc2626', '#fef2f2')
  + _kpiRow_('Informations modifiees (coordonnees)', data.infosModifiees, '#2563eb', '#eff6ff')
  + '</table>'

  + '<div style="display:flex;gap:20px;margin-top:18px">'
  + '<div style="flex:1"><h3 style="color:#1A4E8A;font-size:12px;text-transform:uppercase;border-bottom:2px solid #e2e8f0;padding-bottom:5px">Encadrants les plus actifs</h3>'
  + _rankTable_(data.encadrantsRanking, '#1A4E8A') + '</div>'
  + '<div style="flex:1"><h3 style="color:#f59e0b;font-size:12px;text-transform:uppercase;border-bottom:2px solid #fde68a;padding-bottom:5px">Etudiants les plus actifs</h3>'
  + _rankTable_(data.etudiantsRanking, '#f59e0b') + '</div>'
  + '</div>'

  + '<h3 style="color:#1A4E8A;font-size:13px;text-transform:uppercase;border-bottom:2px solid #e2e8f0;padding-bottom:6px;margin-top:18px">Situation actuelle — Recherche d\'alternance</h3>'
  + h
  + _kpiRow_('En recherche SANS alternance (preinscrits + inscrits)', data.etuSansAlternance.count,   '#dc2626', '#fef2f2')
  + _kpiRow_('En recherche AVEC alternance (preinscrits + inscrits)', data.etuAvecAlternance.count,   '#16a34a', '#f0fdf4')
  + _kpiRow_('En recherche — CV non fait',                            data.etuCVNonFait.count,         '#d97706', '#fffbeb')
  + _kpiRow_('Preinscrits en recherche non contactes &gt; 1 mois',   data.etuPreinscritNonContacte.count, '#dc2626', '#fef2f2')
  + '</table>'

  + '<p style="margin-top:22px;color:#9ca3af;font-size:10px;text-align:center">Rapport généré automatiquement — CRM HECG — Consultez les détails sur l\'onglet Historique → Indicateurs du quotidien</p>'
  + '</div></body></html>';
}

function buildRapportHebdomadaireHTML_(data, lundiStr, dimStr) {
  var hb = data.hebdo || {};
  var h  = '<table style="width:100%;border-collapse:collapse">';

  var campusRows = Object.keys(hb.actifsByCampus || {}).map(function(c){
    return '<tr><td style="padding:5px 12px">' + c + '</td><td style="padding:5px 12px;font-weight:700;color:#1A4E8A">' + (hb.actifsByCampus[c]) + ' étu.</td>'
         + '<td style="padding:5px 12px;color:#555">' + hb.totalOffresVerif + ' offres vérif. / ' + (hb.actifsByCampus[c]) + ' étu. = <b>' + (hb.actifsByCampus[c] > 0 ? (hb.totalOffresVerif / hb.actifsByCampus[c]).toFixed(1) : 'N/A') + '</b></td></tr>';
  }).join('');

  var tauxColor = (hb.tauxObjectifs || 0) >= 70 ? '#16a34a' : (hb.tauxObjectifs >= 50 ? '#d97706' : '#dc2626');

  return '<!DOCTYPE html><html><body style="font-family:Arial,sans-serif;max-width:680px;margin:auto;background:#f1f5f9;padding:24px">'
  + '<div style="background:linear-gradient(135deg,#1A4E8A,#1d4ed8);color:#fff;padding:28px 30px;border-radius:12px 12px 0 0">'
  + '<h1 style="margin:0;font-size:22px">Rapport Hebdomadaire HECG</h1>'
  + '<p style="margin:7px 0 0;opacity:.85;font-size:13px">Semaine du ' + lundiStr + ' au ' + dimStr + ' — Envoi automatique vendredi 17h30</p></div>'
  + '<div style="background:#fff;padding:24px 30px;border-radius:0 0 12px 12px;box-shadow:0 2px 10px rgba(0,0,0,.08)">'

  + '<h3 style="color:#1A4E8A;font-size:13px;text-transform:uppercase;border-bottom:2px solid #e2e8f0;padding-bottom:6px">Indicateurs Majeurs</h3>'
  + h
  + _kpiRow_('Taux de transformation total (offres verifiees / recues)',
      (hb.tauxTransfoTotal||0) + '% (' + (hb.totalOffresVerif||0) + ' / ' + (hb.totalOffresRecu||0) + ')', '#7c3aed', '#f5f3ff')
  + _kpiRow_('Taux de transformation cette semaine',
      (hb.tauxTransfoSemaine||0) + '% (' + (hb.semOffresVerif||0) + ' / ' + (hb.semOffresRecu||0) + ')', '#6366f1', '#eef2ff')
  + _kpiRow_('Etudiants actifs en recherche (total)',
      (hb.totalActifsEnRecherche||0) + ' etudiants', '#1A4E8A', '#eff6ff')
  + _kpiRow_('Objectifs atteints cette semaine',
      (hb.tauxObjectifs||0) + '% (' + (hb.objAtteints||0) + '/' + (hb.objTotal||0) + ')', tauxColor, '#f8fafc')
  + '</table>'

  + (campusRows ? '<h4 style="color:#555;font-size:11px;margin-top:12px;text-transform:uppercase">Offres verifiees / Etudiants en recherche — par campus</h4>'
    + h + campusRows + '</table>' : '')

  + '<h3 style="color:#1A4E8A;font-size:13px;text-transform:uppercase;border-bottom:2px solid #e2e8f0;padding-bottom:6px;margin-top:20px">Activite de la semaine</h3>'
  + h
  + _kpiRow_('Total actions', data.totalActions, '#1A4E8A', '#f8fafc')
  + _kpiRow_('Offres passees en verifiees', data.offresVerifiees, '#7c3aed')
  + _kpiRow_('Offres encore a qualifier (total actuel)', data.offresAQualifier, '#d97706', '#fffbeb')
  + _kpiRow_('Notes carnet etudiants', data.notesCarnetEtu, '#f59e0b')
  + _kpiRow_('Notes carnet entreprise', data.notesCarnetEnt, '#6366f1', '#f8fafc')
  + _kpiRow_('Nouveaux contacts entreprises', data.contactsEntCreated, '#16a34a', '#f0fdf4')
  + _kpiRow_('Contacts entreprises supprimes', data.contactsEntDeleted, '#dc2626', '#fef2f2')
  + _kpiRow_('Nouveaux etudiants crees', data.etuCreated, '#16a34a', '#f0fdf4')
  + _kpiRow_('Etudiants supprimes', data.etuDeleted, '#dc2626', '#fef2f2')
  + _kpiRow_('Informations modifiees', data.infosModifiees, '#2563eb', '#eff6ff')
  + '</table>'

  + '<div style="display:flex;gap:20px;margin-top:18px">'
  + '<div style="flex:1"><h3 style="color:#1A4E8A;font-size:12px;text-transform:uppercase;border-bottom:2px solid #e2e8f0;padding-bottom:5px">Encadrants les plus actifs</h3>'
  + _rankTable_(data.encadrantsRanking, '#1A4E8A') + '</div>'
  + '<div style="flex:1"><h3 style="color:#f59e0b;font-size:12px;text-transform:uppercase;border-bottom:2px solid #fde68a;padding-bottom:5px">Etudiants les plus actifs</h3>'
  + _rankTable_(data.etudiantsRanking, '#f59e0b') + '</div>'
  + '</div>'

  + '<h3 style="color:#1A4E8A;font-size:13px;text-transform:uppercase;border-bottom:2px solid #e2e8f0;padding-bottom:6px;margin-top:18px">Situation actuelle — Recherche d\'alternance</h3>'
  + h
  + _kpiRow_('En recherche SANS alternance', data.etuSansAlternance.count,   '#dc2626', '#fef2f2')
  + _kpiRow_('En recherche AVEC alternance', data.etuAvecAlternance.count,   '#16a34a', '#f0fdf4')
  + _kpiRow_('En recherche — CV non fait',   data.etuCVNonFait.count,         '#d97706', '#fffbeb')
  + _kpiRow_('Preinscrits non contactes &gt; 1 mois', data.etuPreinscritNonContacte.count, '#dc2626', '#fef2f2')
  + '</table>'

  + '<p style="margin-top:22px;color:#9ca3af;font-size:10px;text-align:center">Rapport hebdomadaire automatique — CRM HECG — Consultez les détails sur l\'onglet Historique → Indicateurs majeurs</p>'
  + '</div></body></html>';
}

// ── ACTIVITÉ ÉTUDIANTS DANS LEUR DOSSIER — TOP QUOTIDIEN ────────────
// Remplace l'ancienne alerte mail à chaque écriture étudiant (carnet de route, suivi
// de candidatures...) : chaque écriture reste tracée par logAction_() dans HISTORIQUE
// avec roleAuteur = "Etudiant" (identifie sans ambiguïté une action faite PAR l'étudiant
// dans SON dossier, quelle que soit la fonctionnalité), et un Top 10 quotidien est
// envoyé automatiquement au pôle pédagogique.

/**
 * Agrège les actions faites par les étudiants eux-mêmes (roleAuteur === "Etudiant")
 * dans HISTORIQUE sur la période donnée. dateDebut/dateFin au format "yyyy-MM-dd"
 * (ou null pour tout l'historique).
 * Retourne { total, ranking } où ranking = [{ id, nom, count, detail:[{date,categorie,type,details}] }]
 * trié par nombre d'actions décroissant.
 */
function computeActiviteEtudiants_(ss, dateDebut, dateFin) {
  var debut = dateDebut ? new Date(dateDebut + 'T00:00:00') : null;
  var fin   = dateFin   ? new Date(dateFin   + 'T23:59:59') : null;
  return _computeActiviteEtudiantsEntre_(ss, debut, fin);
}

// Même calcul avec des bornes Date précises (heure comprise) — utilisé par le rapport hebdo du mardi
function _computeActiviteEtudiantsEntre_(ss, debut, fin) {

  var sh = getSheetSafe_(ss, "HISTORIQUE");
  var data = sh.getDataRange().getValues();
  if (data.length <= 1) return { total: 0, ranking: [] };

  var studentsMap = {};
  try {
    var dE = getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues();
    for (var i = 1; i < dE.length; i++) {
      if (!dE[i][0]) continue;
      var id = String(dE[i][0]).trim();
      var fullName = (String(dE[i][3] || "").trim() + " " + String(dE[i][2] || "").trim()).trim();
      if (id && fullName) studentsMap[id] = fullName;
    }
  } catch(e) {}

  var countByStudent = {}, detailByStudent = {}, total = 0;

  for (var r = 1; r < data.length; r++) {
    var row = data[r];
    var d = row[1];
    if (debut && new Date(d) < debut) continue;
    if (fin && new Date(d) > fin) continue;
    if (String(row[3] || "").trim().toLowerCase().replace(/é/g, "e") !== "etudiant") continue;
    var idCible = String(row[6] || "").trim();
    if (!idCible) continue;

    total++;
    countByStudent[idCible] = (countByStudent[idCible] || 0) + 1;
    if (!detailByStudent[idCible]) detailByStudent[idCible] = [];
    detailByStudent[idCible].push({ date: d, categorie: String(row[5] || ""), type: String(row[4] || ""), details: String(row[7] || "") });
  }

  var ranking = Object.keys(countByStudent).map(function(id) {
    return { id: id, nom: studentsMap[id] || id, count: countByStudent[id], detail: detailByStudent[id] };
  }).sort(function(a, b) { return b.count - a.count; });

  return { total: total, ranking: ranking };
}

function handleGetActiviteEtudiants_(p, ss) {
  if (p.roleAuteur !== "Administrateur") return createJsonResponse_({ success: false, message: "Accès refusé" });
  try {
    var data = computeActiviteEtudiants_(ss, p.dateDebut || null, p.dateFin || null);
    return createJsonResponse_({ success: true, data: data });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function buildRapportActiviteEtudiantsHTML_(data, dateStr) {
  var top10 = data.ranking.slice(0, 10);
  var rows = !top10.length
    ? '<tr><td style="padding:14px;color:#9ca3af;font-style:italic;text-align:center">Aucune activité étudiante enregistrée aujourd\'hui.</td></tr>'
    : top10.map(function(e, i) {
        var medal = i === 0 ? '🥇' : (i === 1 ? '🥈' : (i === 2 ? '🥉' : (i + 1)));
        return '<tr style="background:' + (i % 2 ? '#f8fafc' : '#fff') + '">'
          + '<td style="padding:9px 14px;font-weight:800;width:34px;text-align:center">' + medal + '</td>'
          + '<td style="padding:9px 14px;font-weight:700">' + e.nom + '</td>'
          + '<td style="padding:9px 14px;font-weight:800;color:#f59e0b;text-align:right">' + e.count + ' action' + (e.count > 1 ? 's' : '') + '</td>'
          + '</tr>';
      }).join('');

  return '<!DOCTYPE html><html><body style="font-family:Arial,sans-serif;max-width:640px;margin:auto;background:#f1f5f9;padding:24px">'
  + '<div style="background:#f59e0b;color:#fff;padding:26px 30px;border-radius:12px 12px 0 0">'
  + '<h1 style="margin:0;font-size:21px">🎓 Activité des étudiants dans leur dossier — ' + dateStr + '</h1>'
  + '<p style="margin:6px 0 0;opacity:.85;font-size:12px">CRM HECG — Rapport automatique quotidien</p></div>'
  + '<div style="background:#fff;padding:24px 30px;border-radius:0 0 12px 12px;box-shadow:0 2px 10px rgba(0,0,0,.08)">'
  + '<p style="font-size:13px;color:#374151"><b>' + data.total + '</b> action' + (data.total > 1 ? 's' : '') + ' enregistrée' + (data.total > 1 ? 's' : '') + ' aujourd\'hui (carnet de route, suivi de candidatures...).</p>'
  + '<h3 style="color:#f59e0b;font-size:13px;text-transform:uppercase;border-bottom:2px solid #fde68a;padding-bottom:6px;margin-top:18px">🏆 Top 10 des étudiants les plus actifs</h3>'
  + '<table style="width:100%;border-collapse:collapse;margin-top:6px">' + rows + '</table>'
  + '<p style="margin-top:22px;color:#9ca3af;font-size:10px;text-align:center">Détail complet (date, catégorie, contenu) disponible dans l\'onglet Historique → panneau "Activité étudiants".</p>'
  + '</div></body></html>';
}

function sendRapportActiviteEtudiantsAuto() {
  try {
    var ss      = SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ");
    var tz      = Session.getScriptTimeZone();
    var today   = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");
    var todayFr = Utilities.formatDate(new Date(), tz, "dd/MM/yyyy");
    var data    = computeActiviteEtudiants_(ss, today, today);
    var html    = buildRapportActiviteEtudiantsHTML_(data, todayFr);
    GmailApp.sendEmail("polepedagogique@hecg.fr", "Top 10 étudiants les plus actifs — " + todayFr, "",
      { htmlBody: html, name: "CRM HECG — Automatique", from: SENDER_EMAIL });
    logAction_("Système", "Auto", "Action", "Rapport activité étudiants", "Mail", "Top 10 du " + todayFr + " envoyé (" + data.total + " action(s))");
  } catch(e) { Logger.log("Erreur sendRapportActiviteEtudiantsAuto : " + e.toString()); }
}

// --- RAPPORT HEBDO : TOP 10 DES ÉTUDIANTS LES PLUS ACTIFS (mardi ~15h30 → m.mokhtari@hecg.fr) ---
// Période : les 7 jours glissants précédant l'envoi. Une action = un log HISTORIQUE écrit par
// l'étudiant lui-même (rôle "Etudiant") : carnet de route, création/modif de candidature, POSTULER...
var RAPPORT_ACTIVITE_HEBDO_DEST = "m.mokhtari@hecg.fr";

function buildRapportActiviteHebdoHTML_(data, debutFr, finFr) {
  var esc = function(s) { return String(s == null ? "" : s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;"); };
  var tz = Session.getScriptTimeZone();
  var top10 = data.ranking.slice(0, 10);
  var resume = !top10.length
    ? '<tr><td style="padding:14px;color:#9ca3af;font-style:italic;text-align:center">Aucune action étudiante enregistrée sur la semaine.</td></tr>'
    : top10.map(function(e, i) {
        var medal = i === 0 ? '🥇' : (i === 1 ? '🥈' : (i === 2 ? '🥉' : (i + 1)));
        return '<tr style="background:' + (i % 2 ? '#f8fafc' : '#fff') + '">'
          + '<td style="padding:9px 14px;font-weight:800;width:34px;text-align:center">' + medal + '</td>'
          + '<td style="padding:9px 14px;font-weight:700">' + esc(e.nom) + ' <span style="color:#9ca3af;font-weight:400;font-size:11px">(' + esc(e.id) + ')</span></td>'
          + '<td style="padding:9px 14px;font-weight:800;color:#f59e0b;text-align:right">' + e.count + ' action' + (e.count > 1 ? 's' : '') + '</td></tr>';
      }).join('');

  var details = top10.map(function(e, i) {
    // Répartition par catégorie
    var parCat = {};
    e.detail.forEach(function(it) { var c = it.categorie || "Autre"; parCat[c] = (parCat[c] || 0) + 1; });
    var repart = Object.keys(parCat).sort(function(a, b) { return parCat[b] - parCat[a]; })
      .map(function(c) { return esc(c) + ' : <b>' + parCat[c] + '</b>'; }).join(' · ');
    var items = e.detail.slice().sort(function(a, b) { return new Date(b.date) - new Date(a.date); }).map(function(it) {
      var d = it.date ? Utilities.formatDate(new Date(it.date), tz, "EEE dd/MM HH:mm") : "";
      var txt = String(it.details || "");
      if (txt.length > 220) txt = txt.substring(0, 220) + "…";
      return '<tr><td style="padding:5px 8px;color:#92400e;font-weight:700;white-space:nowrap;vertical-align:top;font-size:11px">' + esc(d) + '</td>'
        + '<td style="padding:5px 8px;vertical-align:top;font-size:11px"><b>' + esc(it.categorie) + '</b>' + (it.type ? ' — ' + esc(it.type) : '')
        + '<div style="color:#6b7280;margin-top:2px">' + esc(txt) + '</div></td></tr>';
    }).join('');
    return '<div style="margin-top:16px;border:1px solid #fde68a;border-radius:10px;overflow:hidden">'
      + '<div style="background:#fffbeb;padding:10px 14px"><b>' + (i + 1) + '. ' + esc(e.nom) + '</b> — ' + e.count + ' action' + (e.count > 1 ? 's' : '')
      + '<div style="font-size:11px;color:#6b7280;margin-top:3px">' + repart + '</div></div>'
      + '<table style="width:100%;border-collapse:collapse">' + items + '</table></div>';
  }).join('');

  return '<!DOCTYPE html><html><body style="font-family:Arial,sans-serif;max-width:720px;margin:auto;background:#f1f5f9;padding:24px">'
  + '<div style="background:#f59e0b;color:#fff;padding:26px 30px;border-radius:12px 12px 0 0">'
  + '<h1 style="margin:0;font-size:21px">🎓 Top 10 des étudiants les plus actifs de la semaine</h1>'
  + '<p style="margin:6px 0 0;opacity:.9;font-size:12px">Du ' + debutFr + ' au ' + finFr + ' — CRM HECG, rapport automatique du mardi</p></div>'
  + '<div style="background:#fff;padding:24px 30px;border-radius:0 0 12px 12px;box-shadow:0 2px 10px rgba(0,0,0,.08)">'
  + '<p style="font-size:13px;color:#374151"><b>' + data.total + '</b> action' + (data.total > 1 ? 's' : '') + ' réalisée' + (data.total > 1 ? 's' : '')
  + ' par <b>' + data.ranking.length + '</b> étudiant' + (data.ranking.length > 1 ? 's' : '') + ' dans leur espace (carnet de route, candidatures, offres...).</p>'
  + '<h3 style="color:#f59e0b;font-size:13px;text-transform:uppercase;border-bottom:2px solid #fde68a;padding-bottom:6px;margin-top:18px">🏆 Classement</h3>'
  + '<table style="width:100%;border-collapse:collapse;margin-top:6px">' + resume + '</table>'
  + (details ? '<h3 style="color:#f59e0b;font-size:13px;text-transform:uppercase;border-bottom:2px solid #fde68a;padding-bottom:6px;margin-top:26px">📋 Détail des actions</h3>' + details : '')
  + '</div></body></html>';
}

function sendRapportActiviteEtudiantsHebdo() {
  try {
    var ss    = SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ");
    var tz    = Session.getScriptTimeZone();
    var fin   = new Date();
    var debut = new Date(fin.getTime() - 7 * 24 * 60 * 60 * 1000);
    var debutFr = Utilities.formatDate(debut, tz, "dd/MM/yyyy HH:mm");
    var finFr   = Utilities.formatDate(fin, tz, "dd/MM/yyyy HH:mm");
    var data  = _computeActiviteEtudiantsEntre_(ss, debut, fin);
    var html  = buildRapportActiviteHebdoHTML_(data, debutFr, finFr);
    var sujet = "Top 10 étudiants les plus actifs — semaine du " + Utilities.formatDate(debut, tz, "dd/MM") + " au " + Utilities.formatDate(fin, tz, "dd/MM/yyyy");
    GmailApp.sendEmail(RAPPORT_ACTIVITE_HEBDO_DEST, sujet, "", { htmlBody: html, name: "CRM HECG — Automatique", from: SENDER_EMAIL });
    logAction_("Système", "Auto", "Action", "Rapport activité étudiants", "Mail", "Top 10 hebdo (" + debutFr + " → " + finFr + ") envoyé à " + RAPPORT_ACTIVITE_HEBDO_DEST + " (" + data.total + " action(s))");
  } catch(e) { Logger.log("Erreur sendRapportActiviteEtudiantsHebdo : " + e.toString()); }
}

/**
 * À exécuter UNE SEULE FOIS depuis l'éditeur Apps Script (▶ Exécuter) :
 * envoi du rapport hebdo chaque mardi vers 15h30 (Apps Script garantit ±15 min).
 */
function creerTriggerRapportActiviteHebdo() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'sendRapportActiviteEtudiantsHebdo') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('sendRapportActiviteEtudiantsHebdo').timeBased().onWeekDay(ScriptApp.WeekDay.TUESDAY).atHour(15).nearMinute(30).create();
  Logger.log("✅ Trigger créé : rapport Top 10 étudiants actifs chaque mardi ~15h30");
}

/**
 * À exécuter UNE SEULE FOIS depuis l'éditeur Apps Script.
 * Crée les déclencheurs temporels automatiques.
 */
function setupIndicateursTriggers() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    var fn = t.getHandlerFunction();
    if (fn === 'sendBilanJournalierAuto' || fn === 'sendRapportHebdomadaireAuto' || fn === 'sendRapportActiviteEtudiantsAuto') ScriptApp.deleteTrigger(t);
  });
  // Bilan journalier : tous les jours à ~16h (Apps Script ne garantit pas les minutes)
  ScriptApp.newTrigger('sendBilanJournalierAuto').timeBased().everyDays(1).atHour(16).create();
  // Rapport hebdo : chaque vendredi à ~17h
  ScriptApp.newTrigger('sendRapportHebdomadaireAuto').timeBased().onWeekDay(ScriptApp.WeekDay.FRIDAY).atHour(17).create();
  // Top 10 activité étudiants : tous les jours à ~20h (couvre la journée complète)
  ScriptApp.newTrigger('sendRapportActiviteEtudiantsAuto').timeBased().everyDays(1).atHour(20).create();
  Logger.log("✅ Triggers créés : bilan journalier 16h + rapport hebdo vendredi 17h + top étudiants 20h");
}

function extraireVille_(texte) {
  if (!texte) return "";
  var mArr = texte.match(/marseille[\s\-]*([0-9]{1,2})(?:\s*e(?:r|me|eme)?)?(?:\s*arrondissement)?/i);
  if (mArr) { var n = parseInt(mArr[1]); return "Marseille " + n + (n === 1 ? "er" : "e"); }
  if (/marseille/i.test(texte)) return "Marseille";
  var villes = ["Aix-en-Provence","Paris","Lyon","Bordeaux","Toulon","Nice","Montpellier","Lille","Nantes","Strasbourg","Grenoble","Toulouse","Rennes","Rouen"];
  for (var i = 0; i < villes.length; i++) { if (new RegExp(villes[i],'i').test(texte)) return villes[i]; }
  return "";
}
function handleAspirerOffresGmail_(p, ss) {
  try {
    // Cherche les mails non lus de l'alerte Google
    const threads = GmailApp.search('from:notify-noreply@google.com subject:"Alertes d\'emploi de Google" is:unread', 0, 5);
    const wsOffres = getSheetSafe_(ss, "OFFRES");
    let nbOffresAjoutees = 0;

    threads.forEach(thread => {
      const messages = thread.getMessages();
      messages.forEach(msg => {
        if (msg.isUnread()) {
          const body = msg.getPlainBody(); // Le texte brut du mail
          
          // --- LOGIQUE D'EXTRACTION BASIQUE ---
          // Google Alertes met souvent l'intitulé du poste et l'entreprise sur des lignes séparées.
          // Ici on capture l'alerte de façon générique (il faudra sûrement affiner avec tes vrais mails)
          const lignes = body.split('\n').map(l => l.trim()).filter(l => l.length > 0);
          
          // Exemple d'ajout brut dans le Sheet (Génère un ID, met la date, etc.)
          const idOffre = "OFF-" + Date.now() + "-" + Math.floor(Math.random()*100);
          const dateJour = new Date().toLocaleDateString('fr-FR');
          
          // On ajoute une ligne (Colonne A: ID, B: Date, C: Titre, etc... À ADAPTER SELON TES COLONNES)
          var villeDetectee = extraireVille_(body);
          wsOffres.appendRow([idOffre, dateJour, "Alerte Google Job", "Import Auto", "À traiter", villeDetectee, "", "", "", "", "", "", "", "Nouvelle"]);
          
          nbOffresAjoutees++;
          msg.markRead(); // On marque comme lu pour ne pas le ré-aspirer demain
        }
      });
    });

    logAction_(p.idAuteur, p.roleAuteur, "Création", "Offres", "Import", `Aspiré ${nbOffresAjoutees} offres depuis Gmail`);
    return createJsonResponse_({ success: true, message: `${nbOffresAjoutees} offres importées depuis Gmail !` });
  } catch (e) {
    return createJsonResponse_({ success: false, message: "Erreur aspiration : " + e.toString() });
  }
}

// Classes ouvertes avant l'arrivée de leurs premiers étudiants (une classe n'existe sinon que par ses étudiants)
var CLASSES_OUVERTES = ["BTS2GPME", "AIX_BTS2GPME"];
function handleGetClassesList_(ss) {
  // Mise en cache 20s : ETUDIANTS a de nombreux écrivains dispersés, un TTL court
  // suffit plutôt qu'une invalidation ciblée (même logique que stats_v1).
  return getCachedJsonResponse_('classes_list_v1', 20, function() {
  const d = getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues();
  const classes = CLASSES_OUVERTES.slice();
  for (let i = 1; i < d.length; i++) {
    let c = String(d[i][14] || "").trim(); // Colonne O (Index 14)
    if (c && !classes.includes(c)) classes.push(c);
  }
  return createJsonResponse_({ success: true, data: classes.sort(), referents: _indeJson_(PropertiesService.getScriptProperties().getProperty("INDE_REFS") || "", {}) || {} });
  });
}

function diagnosticLiens_() {
  // On prend juste LE DERNIER mail d'alerte
  const threads = GmailApp.search('from:(notify-noreply@google.com OR googlealerts-noreply@google.com)', 0, 1);
  
  if (threads.length === 0) {
    console.log("Aucun mail trouvé pour le test.");
    return;
  }
  
  const msg = threads[0].getMessages()[0];
  const htmlBody = msg.getBody();
  
  // On cherche ABSOLUMENT TOUS les liens du mail
  const tousLesLiens = htmlBody.match(/href="([^"]+)"/g);
  
  if (tousLesLiens) {
    console.log("--- VOICI LES LIENS CACHÉS DANS VOTRE MAIL ---");
    // On affiche les 15 premiers liens trouvés
    for(let i = 0; i < Math.min(15, tousLesLiens.length); i++) {
      console.log(tousLesLiens[i]);
    }
  } else {
    console.log("Aucun lien trouvé. Le mail est peut-être du texte brut.");
  }
}

function diagnosticUltime_() {
  const threads = GmailApp.search('from:(notify-noreply@google.com OR googlealerts-noreply@google.com)', 0, 1);
  
  if (threads.length === 0) {
    console.log("Aucun mail trouvé.");
    return;
  }
  
  const msg = threads[0].getMessages()[0];
  
  // On récupère le texte brut du mail (sans aucun code caché)
  const texteBrut = msg.getPlainBody();
  
  // On cherche tout ce qui commence par "http" et s'arrête à un espace ou retour à la ligne
  const tousLesLiensBruts = texteBrut.match(/https?:\/\/[^\s]+/g);
  
  if (tousLesLiensBruts) {
    console.log("--- BINGO ! VOICI LES LIENS TROUVÉS DANS LE TEXTE ---");
    // On affiche les 15 premiers liens trouvés
    for(let i = 0; i < Math.min(15, tousLesLiensBruts.length); i++) {
      console.log("Lien " + (i+1) + " : " + tousLesLiensBruts[i]);
    }
  } else {
    console.log("Décidément, il n'y a aucun lien commençant par http dans ce mail !");
    // On affiche les 500 premiers caractères du mail pour voir de quoi il est fait
    console.log("Aperçu du contenu : " + texteBrut.substring(0, 500));
  }
}

/**
 * Enregistre un nouvel échange dans l'onglet SUIVI_PARTENARIAT
 * Colonnes attendues : ID_Partenaire | Auteur | Date | Compte_rendu
 */
function handleAddPartnerNote_(params, ss) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (eLock) {
    return createJsonResponse_({ success: false, message: "Le serveur est occupé, merci de réessayer dans quelques secondes." });
  }
  try {
    const sheet = getSheetSafe_(ss, "SUIVI_PARTENARIAT");

    // Sécurisation de l'auteur
    const auteurFinal = params.idAuteur || params.auteur || "Système";
    const roleFinal = params.roleAuteur || "N/A";

    const idPartenaire = String(params.id_entreprise || params.targetId || "").trim();
    const texteFinal = String(params.texte || "");

    // Garde anti-doublon : si un retry réseau côté client renvoie la même requête,
    // on évite d'ajouter deux fois la même note (même partenaire + même texte en moins de 15s).
    const maintenant = new Date();
    const lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      const checkStart = Math.max(2, lastRow - 4);
      const recentRows = sheet.getRange(checkStart, 1, lastRow - checkStart + 1, 4).getValues();
      for (let i = recentRows.length - 1; i >= 0; i--) {
        const ligne = recentRows[i];
        if (String(ligne[0]).trim() === idPartenaire && String(ligne[3]) === texteFinal) {
          const dateLigne = new Date(ligne[2]);
          if ((maintenant - dateLigne) < 15000) {
            return createJsonResponse_({ success: true, message: "Note déjà enregistrée (doublon évité)." });
          }
        }
      }
    }

    const nouvelleLigne = [
      idPartenaire,
      auteurFinal,
      maintenant,
      texteFinal
    ];

    sheet.appendRow(nouvelleLigne);

    const apercuNote = texteFinal ? texteFinal.substring(0, 80) + (texteFinal.length > 80 ? "…" : "") : "";
    logAction_(auteurFinal, roleFinal, "Création", "Note Partenaire", idPartenaire, "Échange ajouté : « " + apercuNote + " »");
    _invalidatePartnersCache_();
    _invalidatePartnerDetailsCache_(idPartenaire);

    return createJsonResponse_({
      success: true,
      message: "Note enregistrée avec succès dans le carnet de bord."
    });
  } catch (e) {
    return createJsonResponse_({
      success: false,
      message: "Erreur lors de l'enregistrement de la note : " + e.toString()
    });
  } finally {
    lock.releaseLock();
  }
}

function handleGetPartnerHistory_(params, ss) {
  try {
    const id = String(params.id_entreprise || params.targetId || "").trim().toUpperCase();
    const sheet = getSheetSafe_(ss, "SUIVI_PARTENARIAT");
    const rows = sheet.getDataRange().getValues();
    const data = [];
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0] || "").trim().toUpperCase() !== id) continue;
      data.push({ auteur: rows[i][1], date: rows[i][2], texte: rows[i][3] });
    }
    data.reverse();
    return createJsonResponse_({ success: true, data });
  } catch(e) {
    return createJsonResponse_({ success: false, data: [], message: e.toString() });
  }
}

function handleGetActivityStats_(p, ss) {
  try {
    const period = parseInt(p.period) || 0; // 0=tout, sinon nb de jours
    const now = new Date();
    const tz = Session.getScriptTimeZone();

    // Email → Prénom Nom (PERSONNEL col G=email, C=prénom, B=nom)
    const persMap = {};
    try {
      const dPers = getSheetSafe_(ss, "PERSONNEL").getDataRange().getValues();
      for (let i = 1; i < dPers.length; i++) {
        const em = String(dPers[i][6] || "").trim().toLowerCase();
        if (em) persMap[em] = (String(dPers[i][2]||"")+" "+String(dPers[i][1]||"")).trim();
      }
    } catch(e) {}

    // ID étudiant → Prénom Nom (ETUDIANTS col A=id, C=nom, D=prénom)
    const etuMap = {};
    try {
      const dEtu = getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues();
      for (let i = 1; i < dEtu.length; i++) {
        const id = String(dEtu[i][0] || "").trim();
        if (id) etuMap[id] = (String(dEtu[i][3]||"")+" "+String(dEtu[i][2]||"")).trim();
      }
    } catch(e) {}

    const histData = getSheetSafe_(ss, "HISTORIQUE").getDataRange().getValues();
    const STU_CATS = ['dossier étudiant','carnet de route','note étudiant','note etudiant'];
    const cutoff = period > 0 ? new Date(now.getTime() - period * 86400000) : null;

    const byPerson = {}, byStudent = {};
    // Pour "aujourd'hui" (dashboard) : cutoff = minuit aujourd'hui
    const todayStart = new Date(now.getFullYear(), now.getMonth(), now.getDate());
    const byPersonToday = {}, byStudentToday = {};

    for (let i = 1; i < histData.length; i++) {
      const row = histData[i];
      if (!row[1]) continue;
      const d = new Date(row[1]);
      const em = String(row[2] || "").trim().toLowerCase();
      const cat = String(row[5] || "").trim().toLowerCase();
      const cible = String(row[6] || "").trim();
      if (!em) continue;

      const name = persMap[em] || em;
      const isStu = STU_CATS.some(c => cat.includes(c));

      // Stats période (filtres trophées)
      if (!cutoff || d >= cutoff) {
        byPerson[name] = (byPerson[name] || 0) + 1;
        if (isStu && cible) {
          const sName = etuMap[cible] || cible;
          byStudent[sName] = (byStudent[sName] || 0) + 1;
        }
      }

      // Stats "aujourd'hui" (dashboard)
      if (d >= todayStart) {
        byPersonToday[name] = (byPersonToday[name] || 0) + 1;
        if (isStu && cible) {
          const sName = etuMap[cible] || cible;
          byStudentToday[sName] = (byStudentToday[sName] || 0) + 1;
        }
      }
    }

    const topPerson  = Object.keys(byPersonToday).sort((a,b) => byPersonToday[b]-byPersonToday[a])[0] || null;
    const topStudent = Object.keys(byStudentToday).sort((a,b) => byStudentToday[b]-byStudentToday[a])[0] || null;

    return createJsonResponse_({
      success: true, byPerson, byStudent,
      topPerson,  topPersonCount:  topPerson  ? byPersonToday[topPerson]  : 0,
      topStudent, topStudentCount: topStudent ? byStudentToday[topStudent] : 0
    });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

/**
 * CRM HECG - Système de Sauvegarde Automatique
 * Crée une copie de la base dans le dossier spécifié 2 fois par jour.
 */

function backupDatabase() {
  // ID du dossier de destination (extrait de votre lien)
  const FOLDER_ID_BACKUPS = "1xTUfVgbMVT_puAyvUvO77HrGkIKwuKuC"; 
  const MAX_BACKUPS_TO_KEEP = 14; // Garde environ 1 semaine de copies (2x par jour)
  
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const folder = DriveApp.getFolderById(FOLDER_ID_BACKUPS);
    
    // Génération du nom avec date et heure
    const now = new Date();
    const timestamp = Utilities.formatDate(now, Session.getScriptTimeZone(), "yyyy-MM-dd_HH'h'mm");
    const backupName = "Sauvegarde_CRM_" + timestamp;
    
    // Création de la copie
    const currentFile = DriveApp.getFileById(ss.getId());
    currentFile.makeCopy(backupName, folder);
    
    console.log("✅ Sauvegarde réussie : " + backupName);
    
    // Nettoyage des anciennes versions
    cleanupOldBackups_(folder, MAX_BACKUPS_TO_KEEP);
    
  } catch (e) {
    console.error("❌ Erreur lors de la sauvegarde : " + e.toString());
  }
}

/**
 * Supprime les fichiers les plus anciens si le nombre limite est dépassé.
 */
function cleanupOldBackups_(folder, maxFiles) {
  const files = folder.getFiles();
  const fileList = [];
  
  while (files.hasNext()) {
    fileList.push(files.next());
  }
  
  // Trier par date de création (du plus récent au plus ancien)
  fileList.sort((a, b) => b.getDateCreated() - a.getDateCreated());
  
  // Supprimer les fichiers qui dépassent la limite
  if (fileList.length > maxFiles) {
    for (let i = maxFiles; i < fileList.length; i++) {
      fileList[i].setTrashed(true);
      console.log("🗑️ Ancienne sauvegarde supprimée : " + fileList[i].getName());
    }
  }
}
function handleUpdateStudent_(p, ss) {
  const idCherche = String(p.id_etu || "").trim().toUpperCase();
  let actualIdInSheet = idCherche;
  let oldRow = null;

  try {
    const sheet = getSheetSafe_(ss, "ETUDIANTS");
    const data = sheet.getDataRange().getValues();
    let rowIndex = -1;

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim().toUpperCase() === idCherche) {
        rowIndex = i + 1;
        break;
      }
    }

    if (rowIndex === -1) return createJsonResponse_({ success: false, message: "Élève introuvable" });

    oldRow = data[rowIndex - 1];
    actualIdInSheet = String(oldRow[0]);

    const oldIdEnt = String(oldRow[11] || "").trim();
    const newIdEnt = String(p.id_ent || "").trim();
    if (oldIdEnt && newIdEnt !== oldIdEnt) {
      try {
        _saveAncienLien_(ss, {
          idEtu: actualIdInSheet,
          nom: String(oldRow[2]||""),
          prenom: String(oldRow[3]||""),
          classe: String(oldRow[14]||""),
          campus: String(oldRow[22]||""),
          idEnt: oldIdEnt,
          nomEnt: String(oldRow[21]||""),
          motif: newIdEnt ? "Changement d'entreprise" : "Entreprise retirée"
        });
      } catch(e) {}
    }

    // Changement de classe / campus (ou référent vide) : référent pédagogique fixé selon la classe
    try {
      const classeChange = String(oldRow[14] || "").trim() !== String(p.classe || "").trim() || String(oldRow[22] || "").trim() !== String(p.campus || "").trim();
      if (classeChange || !String(p.refPerso || "").trim()) { const refAuto = _referentPourClasse_(p.classe, p.campus); if (refAuto) p.refPerso = refAuto; }
    } catch (eRef) {}

    let typoFinale = String(p.forceTypo || "PROSPECT").trim().toUpperCase();
    // Si une date de sortie est définie, la typo est forcément SORTIE
    if (p.sortie && String(p.sortie).trim() && !/^REFUS/.test(typoFinale) && !/ALUMNI/.test(typoFinale)) typoFinale = "SORTIE";   // un étudiant refusé reste REFUSÉ
    // Alumni : sortie en fin d'études (diplôme obtenu ou échoué) — statut « SORTIE ALUMNI » (garder le contact)
    var motifFin = p.motifSortie !== undefined ? p.motifSortie : oldRow[19];
    if (p.sortie && String(p.sortie).trim() && /^SORTIE/.test(typoFinale) && _estFinEtudes_(motifFin)) typoFinale = "SORTIE ALUMNI";

    const updatedRow = [
      oldRow[0],           // A : id_etu
      p.mdp || oldRow[1],  // B : MDP
      p.nom,               // C : Nom_etu
      p.prenom,            // D : Prenom_etu
      p.mail,              // E : Mail_etu
      p.tel,               // F : Tel_etu
      p.cv,                // G : CV
      p.refPerso,          // H : Ref_Perso
      oldRow[8]  || "",    // I : (préservé)
      oldRow[9]  || "",    // J : (préservé)
      oldRow[10] || "",    // K : (préservé)
      p.id_ent || "",      // L : id_entreprise
      p.id_cont || "",     // M : id_contact
      p.statut,            // N : Statut
      p.classe,            // O : Classe
      p.faitCV || "Non",   // P : Atelier_CV
      p.faitLI || "Non",   // Q : Atelier_LinkedIn
      "'" + p.entree,      // R : Entree_etu
      p.sortie,            // S : sortie_etu
      p.motifSortie !== undefined ? p.motifSortie : (oldRow[19] || ""),  // T : motifsortie
      typoFinale,          // U : Typo
      p.entreprise || "",  // V : Nom_entreprise
      p.campus || "",      // W : Campus
      oldRow[23] || "",    // X : Identifiant Elève
      p.cvTech || "Non",  // Y : CV Tech
      oldRow[25] || "",    // Z : (préservé)
      (p.mailHecg !== undefined ? p.mailHecg : (oldRow[26] || ""))  // AA : Mail HECG (adresse mail domaine)
    ];

    sheet.getRange(rowIndex, 1, 1, updatedRow.length).setValues([updatedRow]);

    // Log immédiatement après la sauvegarde, pendant que oldRow est accessible
    try {
      const texteLog = (p.detailsLog && p.detailsLog !== "") ? p.detailsLog : "Mise à jour fiche étudiant";
      logAction_(p.idAuteur, p.roleAuteur, "Modification", "Dossier étudiant", actualIdInSheet, texteLog);
    } catch(eLog) {}
    _invalidatePartnersCache_(); // le changement peut affecter le compteur d'alternants/score entreprise
    _invalidateStudentDetailsCache_(actualIdInSheet);
    if (oldIdEnt) _invalidatePartnerDetailsCache_(oldIdEnt);
    if (newIdEnt && newIdEnt !== oldIdEnt) _invalidatePartnerDetailsCache_(newIdEnt);

    return createJsonResponse_({ success: true, message: "Mise à jour réussie", typoSaved: typoFinale });
  } catch (erreur) {
    return createJsonResponse_({ success: false, message: erreur.toString() });
  }
}



function handleChangeStudentMdp_(p, ss) {
  try {
    const idCherche = String(p.id_etu || "").trim().toUpperCase();
    const sheet = getSheetSafe_(ss, "ETUDIANTS");
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim().toUpperCase() === idCherche) {
        sheet.getRange(i + 1, 2).setValue(p.mdp); // Colonne B uniquement
        return createJsonResponse_({ success: true });
      }
    }
    return createJsonResponse_({ success: false, message: "Élève introuvable" });
  } catch (e) {
    return createJsonResponse_({ success: false, message: e.toString() });
  }
}

// ==========================================
// ALERTES ÉTUDIANTS (parallèle aux alertes partenaires)
// Sheet : ALERTES_ETUDIANTS — Colonnes : A:ID | B:ID_Etu | C:Date | D:Message | E:Fréquence | F:Statut | G:Email_Destinataire
// ==========================================

function handleSetStudentAlert_(p, ss) {
  try {
    let sheet;
    try { sheet = getSheetSafe_(ss, "ALERTES_ETUDIANTS"); }
    catch(e) {
      sheet = ss.insertSheet("ALERTES_ETUDIANTS");
      sheet.appendRow(["ID", "ID_Etudiant", "Date", "Message", "Frequence", "Statut", "Email_Destinataire"]);
      sheet.setFrozenRows(1);
    }
    const newId = "ALE" + Math.floor(1000 + Math.random() * 9000);
    const idEtu = String(p.targetId || p.id_etudiant || "").trim();
    if (!idEtu) return createJsonResponse_({ success: false, message: "Impossible de créer une alerte sans nom d'étudiant. Veuillez sélectionner un étudiant valide." });
    sheet.appendRow([
      newId,
      idEtu,
      p.date || new Date(),
      p.message || p.msg || "Relance à effectuer",
      p.frequence || p.freq || "Unique",
      "À faire",
      p.destinataire || "m.mokhtari@hecg.fr"
    ]);
    const dateAlerte = p.date ? new Date(p.date).toLocaleDateString('fr-FR') : "?";
    const msgApercu = (p.message || p.msg || "Relance").substring(0, 60);
    logAction_(p.idAuteur, p.roleAuteur, "Création", "Alertes Étudiants", idEtu, "Alerte programmée le " + dateAlerte + " : « " + msgApercu + " » (" + (p.frequence || p.freq || "Unique") + ")");
    const msnId = creerMissionDepuisAlerte_(ss, p, "Étudiant", idEtu);
    notifierMMOKEtCreerMission_(ss, p, "Étudiant", idEtu, "creation", p.message || p.msg || "Relance");
    _invalidateStudentAlertsCache_();
    const msgRetour = msnId ? "Alerte étudiant créée + Mission " + msnId + " déclenchée !" : "Alerte étudiant créée !";
    return createJsonResponse_({ success: true, message: msgRetour, missionId: msnId || null });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// Invalide le cache de handleGetAllStudentAlerts_ après toute écriture sur ALERTES_ETUDIANTS.
function _invalidateStudentAlertsCache_() {
  try { CacheService.getScriptCache().remove('alerts_students_v1'); } catch(e) {}
}

function handleGetAllStudentAlerts_(p, ss) {
  // Mise en cache 20s : évite de relire ALERTES_ETUDIANTS + ETUDIANTS à chaque ouverture.
  return getCachedJsonResponse_('alerts_students_v1', 20, function() {
  try {
    let sheet;
    try { sheet = getSheetSafe_(ss, "ALERTES_ETUDIANTS"); }
    catch(e) { return createJsonResponse_({ success: true, data: [] }); }
    const dA = sheet.getDataRange().getValues();
    const dE = getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues();

    const etuMap = {};
    for (let j = 1; j < dE.length; j++) {
      const eid = String(dE[j][0] || "").trim();
      if (eid) etuMap[eid] = (String(dE[j][3] || "").trim() + " " + String(dE[j][2] || "").trim()).trim();
    }

    const list = [];
    for (let i = 1; i < dA.length; i++) {
      if (!dA[i][0] || dA[i][5] === "Terminé" || dA[i][5] === "Annulé") continue;
      const dateObj = new Date(dA[i][2]);
      list.push({
        id: dA[i][0],
        etuId: dA[i][1],
        nomEtudiant: etuMap[String(dA[i][1]).trim()] || ("ID : " + dA[i][1]),
        dateRaw: dateObj.toISOString(),
        date: dateObj.toLocaleDateString('fr-FR'),
        msg: dA[i][3],
        freq: dA[i][4],
        destinataire: dA[i][6] || ""
      });
    }
    list.sort((a, b) => new Date(a.dateRaw) - new Date(b.dateRaw));
    return createJsonResponse_({ success: true, data: list });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
  });
}

function handleCompleteStudentAlert_(p, ss) {
  try {
    const sheet = getSheetSafe_(ss, "ALERTES_ETUDIANTS");
    const dA = sheet.getDataRange().getValues();
    for (let i = 1; i < dA.length; i++) {
      if (String(dA[i][0]) === p.id) {
        const idEtu = String(dA[i][1]);
        const msgAlerte = String(dA[i][3] || "").substring(0, 60);
        if (dA[i][4] === "Unique") {
          sheet.getRange(i + 1, 6).setValue("Terminé");
          logAction_(p.idAuteur, p.roleAuteur, "Action", "Alertes Étudiants", idEtu, "Alerte marquée Terminée : « " + msgAlerte + " »");
        } else {
          const newDate = new Date(dA[i][2]);
          if (dA[i][4] === "Hebdomadaire") newDate.setDate(newDate.getDate() + 7);
          else if (dA[i][4] === "Mensuelle") newDate.setMonth(newDate.getMonth() + 1);
          else if (dA[i][4] === "Trimestrielle") newDate.setMonth(newDate.getMonth() + 3);
          sheet.getRange(i + 1, 3).setValue(newDate);
          logAction_(p.idAuteur, p.roleAuteur, "Action", "Alertes Étudiants", idEtu, "Alerte récurrente complétée, prochaine: " + newDate.toLocaleDateString('fr-FR') + " : « " + msgAlerte + " »");
        }
        notifierMMOKEtCreerMission_(ss, p, "Étudiant", idEtu, "cloture", msgAlerte);
        _invalidateStudentAlertsCache_();
        return createJsonResponse_({ success: true });
      }
    }
    return createJsonResponse_({ success: false, message: "Alerte non trouvée" });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleUpdateStudentAlert_(p, ss) {
  try {
    const sheet = getSheetSafe_(ss, "ALERTES_ETUDIANTS");
    const dA = sheet.getDataRange().getValues();
    for (let i = 1; i < dA.length; i++) {
      if (String(dA[i][0]) === p.id) {
        const idEtu = String(dA[i][1]);
        sheet.getRange(i + 1, 3).setValue(p.date);
        sheet.getRange(i + 1, 4).setValue(p.msg);
        sheet.getRange(i + 1, 5).setValue(p.freq);
        sheet.getRange(i + 1, 7).setValue(p.destinataire);
        const newDate = p.date ? new Date(p.date).toLocaleDateString('fr-FR') : "?";
        logAction_(p.idAuteur, p.roleAuteur, "Modification", "Alertes Étudiants", idEtu, "Alerte modifiée → Date: " + newDate + " | « " + String(p.msg || "").substring(0, 60) + " »");
        _invalidateStudentAlertsCache_();
        return createJsonResponse_({ success: true });
      }
    }
    return createJsonResponse_({ success: false });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleCancelStudentAlert_(p, ss) {
  try {
    const sheet = getSheetSafe_(ss, "ALERTES_ETUDIANTS");
    const dA = sheet.getDataRange().getValues();
    for (let i = 1; i < dA.length; i++) {
      if (String(dA[i][0]) === p.id) {
        const idEtu = String(dA[i][1]);
        const msgAlerte = String(dA[i][3] || "").substring(0, 60);
        sheet.getRange(i + 1, 6).setValue("Annulé");
        logAction_(p.idAuteur, p.roleAuteur, "Action", "Alertes Étudiants", idEtu, "Alerte annulée : « " + msgAlerte + " »");
        _invalidateStudentAlertsCache_();
        return createJsonResponse_({ success: true });
      }
    }
    return createJsonResponse_({ success: false });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// ==========================================
// ASPIRATION HELLOWORK
// ==========================================

function aspirerHelloWork() {
  const ss = SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ");
  const sheet = getSheetSafe_(ss, "OFFRES");

  // 1. RECHERCHE : emails non lus de HelloWork
  const threads = GmailApp.search('from:(alerte@emails.hellowork.com OR notification@emails.hellowork.com) is:unread', 0, 20);
  console.log("HelloWork - Conversations examinées : " + threads.length);

  const data = sheet.getDataRange().getValues();

  // 2. ANTI-DOUBLON : clé (Poste + Entreprise) + URL
  const offresExistantes = data.map(r =>
    _cleOffreActive_(r).toLowerCase().replace(/\s+/g, '')
  );
  const urlsExistantes = data.map(r => String(r[1]).trim());

  let nbNouveautes = 0;

  threads.forEach(thread => {
    thread.getMessages().forEach(msg => {
      if (!msg.isUnread()) return;

      const body = msg.getBody(); // HTML brut

      // 3. REGEX : un bloc complet d'offre HelloWork
      // Groupe 1 = URL (href dans <a class="dark-style-color...">)
      // Groupe 2 = Poste (texte du lien)
      // Groupe 3 = Entreprise (texte du <td class="dark-style-color"> suivant)
      // Groupe 4 = Lieu (texte du <td style="background-color:#F6F6F6"> suivant)
      const regexBloc = /<a\b[^>]*class="[^"]*dark-style-color[^"]*"[^>]*href="([^"]+)"[^>]*>([\s\S]*?)<\/a>[\s\S]*?<td\b[^>]*class=(?:"[^"]*dark-style-color[^"]*"|dark-style-color)[^>]*>([\s\S]*?)<\/td>[\s\S]*?<td\b[^>]*background-color:#F6F6F6[^>]*>([\s\S]*?)<\/td>/gi;

      let match;
      let nbMatchsDansCeMessage = 0;
      while ((match = regexBloc.exec(body)) !== null) {
        const url        = match[1].replace(/&amp;/g, '&').trim();
        const poste      = match[2].replace(/<[^>]+>/g, '').replace(/\s+/g, ' ').trim();
        const entreprise = match[3].replace(/<[^>]+>/g, '').replace(/\s+/g, ' ').trim();
        const lieu       = match[4].replace(/<[^>]+>/g, '').replace(/\s+/g, ' ').trim();

        if (!poste || !entreprise) continue;

        // 4. VÉRIFICATION DOUBLON
        const cleDoublon = (poste + entreprise).toLowerCase().replace(/\s+/g, '');
        if (offresExistantes.includes(cleDoublon) || urlsExistantes.includes(url)) continue;
        const clsHw = _classerContratOffre_("HW-", "HelloWork", poste, "", "");
        if (clsHw.code === "non") { _offresEcartees_.push("HelloWork : " + poste + " (" + clsHw.raison + ")"); nbMatchsDansCeMessage++; continue; } // pas une alternance

        // 5. INSERTION
        const idOffre = "HW-" + Date.now() + "-" + Math.floor(Math.random() * 100);
        sheet.appendRow([
          idOffre,           // A : ID
          url,               // B : URL
          new Date(),        // C : Date d'aspiration
          "HelloWork",       // D : Plateforme
          entreprise,        // E : Entreprise
          lieu,              // F : Lieu
          "", "", "",        // G, H, I
          "À qualifier",     // J (index 9)
          "", "", "",        // K, L, M
          "Non partagée",    // N (index 13)
          poste,             // O (index 14)
          _typeContratAspire_(clsHw), // P : Alternance / Stage / À vérifier
          "Alerte HelloWork" // Q
        ]);

        offresExistantes.push(cleDoublon);
        urlsExistantes.push(url);
        nbNouveautes++;
        nbMatchsDansCeMessage++;
      }

      console.log("HelloWork - Email analysé, regex matches : " + nbMatchsDansCeMessage + " | Sujet : " + msg.getSubject());

      // 6. MARQUER COMME LU seulement si le regex a trouvé des données (sinon conserver pour re-traitement après fix)
      if (nbMatchsDansCeMessage > 0) msg.markRead();
    });
  });

  console.log("HelloWork - TERMINÉ : " + nbNouveautes + " nouvelles offres ajoutées.");
}

// ==========================================
// ASPIRATION HELLOWORK — RECHERCHE DIRECTE (sans dépendre des alertes e-mail)
// Les alertes HelloWork ne remontent que les offres du « profil » du compte : des
// alternances publiées sur le site n'arrivaient jamais (ex. Apprenti Comptable Sonepar,
// 17/12/2026). On interroge donc directement le moteur HelloWork, contrat = Alternance.
// ==========================================

// Clé anti-doublon « poste + entreprise » d'une ligne OFFRES. Une offre Obsolète ou Pourvue ne bloque plus
// une nouvelle publication de la même annonce (ex. Sonepar « Apprenti Comptable » republiée le 17/12/2026
// sous un nouvel identifiant, écartée à tort car une copie obsolète de septembre existait).
function _cleOffreActive_(r) {
  return /obsol|pourvu/i.test(String(r[9] || "")) ? "\u0000inactive" : String(r[14]) + String(r[4]);
}

function aspirerHelloWorkRecherche() {
  const ss = SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ");
  const sheet = getSheetSafe_(ss, "OFFRES");
  const MOTS = ["comptable", "comptabilite", "paie", "gestion administrative", "assistant administratif",
                "assistant de direction", "controle de gestion", "association", "mode", "vendeur", "vendeuse",
                "conseiller de vente", "commercial", "accueil", "secretaire", "assistant ressources humaines",
                "charge de recrutement", "ressources humaines", "gestionnaire"];
  const VILLES = ["Marseille", "Aix-en-Provence"];
  const UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0 Safari/537.36";

  const data = sheet.getDataRange().getValues();
  const urls = new Set(data.map(r => String(r[1]).split('?')[0].trim()));
  const cles = new Set(data.map(r => _cleOffreActive_(r).toLowerCase().replace(/\s+/g, '')));
  const idsHw = new Set();
  data.forEach(r => { const m = String(r[1]).match(/hellowork\.com\/fr-fr\/emplois\/(\d+)\.html/); if (m) idsHw.add(m[1]); });
  const dec = t => String(t || "").replace(/&#x([0-9a-f]+);/gi, (m, h) => String.fromCharCode(parseInt(h, 16)))
    .replace(/&#(\d+);/g, (m, d) => String.fromCharCode(+d)).replace(/&quot;/g, '"').replace(/&apos;/g, "'")
    .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&').replace(/\s+/g, ' ').trim();

  const RX_ECOLE_HW = /\b(cfa|studi|iscod|ed.?up|business school|pnbs|idev formation|victoria formation|ifcdis|walter learning|ecole|école|institut sup[ée]rieur|centre europ[ée]en de formation|pigier|nextu|mbway|ipac|groupe ige?s)\b/i;
  let nbAjout = 0, nbPages = 0, nbErreurs = 0, nbVues = 0, nbEcoles = 0;
  const lignes = [];
  VILLES.forEach(ville => MOTS.forEach(mot => {
    for (let p = 1; p <= 4; p++) {
      const url = "https://www.hellowork.com/fr-fr/emploi/recherche.html?k=" + encodeURIComponent(mot) +
                  "&l=" + encodeURIComponent(ville) + "&c=Alternance&ray=20&p=" + p;
      let html = "";
      try {
        Utilities.sleep(250);
        const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true, headers: { "User-Agent": UA, "Accept-Language": "fr-FR,fr;q=0.9" } });
        if (res.getResponseCode() !== 200) { nbErreurs++; break; }
        html = res.getContentText();
      } catch (e) { nbErreurs++; break; }
      nbPages++;
      // Carte d'offre : <a href="/fr-fr/emplois/ID.html" ... aria-label="Voir offre de POSTE à LIEU, chez ENTREPRISE, pour un CONTRAT, ...">
      const rx = /<a\b[^>]*?href="(\/fr-fr\/emplois\/(\d+)\.html)"[^>]*?aria-label="Voir offre de ([^"]*)"/g;
      let m, nbCartes = 0;
      while ((m = rx.exec(html)) !== null) {
        nbCartes++; nbVues++;
        const id = m[2];
        if (idsHw.has(id)) continue;
        const lab = dec(m[3]);
        const mm = lab.match(/^(.*) (?:à|a) (.*?), chez (.*?), pour (?:un|une) ([^,]*)/);
        const poste = mm ? mm[1].trim() : lab;
        const lieu = mm ? mm[2].trim() : ville;
        const entreprise = mm ? mm[3].replace(/,\s*super recruteur\s*$/i, "").trim() : "";
        const contrat = mm ? mm[4].trim() : "Alternance";
        const urlOffre = "https://www.hellowork.com" + m[1];
        idsHw.add(id);
        // Annonces postées par des écoles / CFA concurrents (Studi, ISCOD, PNBS…) : pas un employeur → écartées (tracées)
        if (RX_ECOLE_HW.test(entreprise)) { nbEcoles++; continue; }
        const cle = (poste + entreprise).toLowerCase().replace(/\s+/g, '');
        if (urls.has(urlOffre) || (entreprise && cles.has(cle))) continue;
        // Contrat « Alternance » donné par HelloWork = source sûre ; sinon on classe sur l'intitulé
        const cls = /alternan|apprenti|professionnalisation/i.test(contrat) ? { code: "alternance" }
                  : _classerContratOffre_("HW-", "HelloWork", poste, contrat, "");
        if (cls.code === "non") { _offresEcartees_.push("HelloWork : " + poste + " (" + (cls.raison || contrat) + ")"); continue; }
        lignes.push([
          "HW-" + id, urlOffre, new Date(), "HelloWork", entreprise || "Non communiquée", lieu,
          "", "", "", "À qualifier", "", "", "", "Non partagée",
          poste, cls.code === "alternance" ? "Alternance" : _typeContratAspire_(cls), "Recherche HelloWork « " + mot + " » — " + ville,
          calculerDateExpiration_(15)
        ]);
        urls.add(urlOffre); cles.add(cle); nbAjout++;
      }
      if (nbCartes < 30) break; // dernière page atteinte
    }
  }));
  if (lignes.length) {
    const largeur = Math.max(sheet.getLastColumn(), 18);
    const rows = lignes.map(l => { const r = l.slice(); while (r.length < largeur) r.push(""); return r; });
    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, largeur).setValues(rows);
  }
  console.log("HelloWork recherche — " + nbAjout + " ajoutée(s), " + nbVues + " cartes vues, " + nbPages + " pages, " + nbErreurs + " erreur(s)");
  try { logAction_("Système", "Auto", "Action", "Offres — aspiration", "HelloWork (recherche directe)", nbAjout + " offre(s) ajoutée(s) — " + nbVues + " annonces alternance vues sur " + nbPages + " pages (" + VILLES.join(", ") + "), " + nbEcoles + " annonce(s) d'écoles/CFA écartée(s)" + (nbErreurs ? " — " + nbErreurs + " page(s) en erreur" : "")); } catch (eL) {}
  return nbAjout;
}

// ==========================================
// TRIGGER : ASPIRATION QUOTIDIENNE 06h + 17h
// ==========================================

function creerTriggersAspiration() {
  // Supprimer les triggers toutAspirer existants pour éviter les doublons
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === "toutAspirer") ScriptApp.deleteTrigger(t);
  });

  ScriptApp.newTrigger("toutAspirer").timeBased().everyDays(1).atHour(6).create();
  ScriptApp.newTrigger("toutAspirer").timeBased().everyDays(1).atHour(17).create();

  console.log("Triggers créés : toutAspirer à 06h00 et 17h00.");
}

// ==========================================
// DIAGNOSTIC HELLOWORK (À supprimer après)
// ==========================================

function diagnosticHelloWork_() {
  const threads = GmailApp.search('from:(alerte@emails.hellowork.com OR notification@emails.hellowork.com)', 0, 1);
  if (threads.length === 0) { console.log("Aucun email HelloWork trouvé."); return; }

  const msg = threads[0].getMessages()[0];
  const body = msg.getBody();

  console.log("=== SUJET ===");
  console.log(msg.getSubject());
  console.log("=== TAILLE HTML total : " + body.length + " caractères ===");

  // Trouver où commence le contenu des offres (après le gros bloc CSS)
  const bodyTagIdx = body.indexOf('<body');
  console.log("=== <body> commence à l'index : " + bodyTagIdx + " ===");

  // Chercher les premiers liens <a href= dans le body
  const firstHref = body.indexOf('href=', bodyTagIdx);
  console.log("=== Premier href à l'index : " + firstHref + " ===");

  // Montrer 3000 caractères autour du premier lien pour voir la structure réelle
  const start = Math.max(0, firstHref - 200);
  console.log("=== STRUCTURE AUTOUR DU PREMIER LIEN ===");
  console.log(body.substring(start, start + 3000));

  // Montrer le HTML autour du 1er <a class="dark-style-color"> pour voir la structure entreprise/lieu
  const idxDarkLink = body.indexOf('class="dark-style-color');
  if (idxDarkLink > -1) {
    console.log("=== HTML autour du 1er lien dark-style-color (structure offre) ===");
    console.log(body.substring(idxDarkLink - 100, idxDarkLink + 4000));
  }
}

// ==========================================
// MODULE MISSIONS — ASPIRATION, API
// ==========================================

/**
 * Scanne les emails ENVOYÉS par m.mokhtari@hecg.fr contenant #mission ou #MMOK,
 * applique un libellé "Mission_Traitee" pour éviter les doublons,
 * et insère les données dans l'onglet MISSIONS.
 * Structure MISSIONS : A:ID | B:Date | C:Heure | D:Email_Dest | E:Nom_Collab | F:CC | G:Objet | H:Corps | I:Statut | J:Notes | K:Date_Maj
 */
function aspirerMissionsGmail() {
  const ss = SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ");

  // --- Initialisation de la feuille MISSIONS ---
  let sheet;
  try {
    sheet = getSheetSafe_(ss, "MISSIONS");
  } catch(e) {
    sheet = ss.insertSheet("MISSIONS");
    sheet.appendRow(["ID", "Date", "Heure", "Email_Dest", "Nom_Collab", "CC", "Objet", "Corps", "Statut", "Notes", "Date_Maj"]);
    sheet.setFrozenRows(1);
    sheet.getRange("1:1").setFontWeight("bold");
  }

  // --- Libellé anti-doublon ---
  const LABEL_NAME = "Mission_Traitee";
  let label = GmailApp.getUserLabelByName(LABEL_NAME);
  if (!label) label = GmailApp.createLabel(LABEL_NAME);

  // --- Récupération du référentiel Personnel pour les noms ---
  const dPerso = getPersonnelDataCached_(ss);
  const emailToNom = {};
  for (let i = 1; i < dPerso.length; i++) {
    const email = String(dPerso[i][6] || "").trim().toLowerCase();
    if (email) emailToNom[email] = (dPerso[i][2] + " " + dPerso[i][1]).trim(); // Nom Prénom
  }

  // --- Recherche dans les mails ENVOYÉS ---
  // On cherche dans "sent" les mails contenant les hashtags cibles
  const query = 'in:sent (#mission OR #Mission OR #MISSION OR #MMOK)';
  const threads = GmailApp.search(query, 0, 50);

  let nbInseres = 0;

  threads.forEach(function(thread) {
    // Si le thread a déjà le libellé → déjà traité, on skip
    const labels = thread.getLabels().map(l => l.getName());
    if (labels.includes(LABEL_NAME)) return;

    const messages = thread.getMessages();
    messages.forEach(function(msg) {
      const fromRaw = msg.getFrom() || "";
      // On ne traite que les mails envoyés par MMOK
      if (!fromRaw.toLowerCase().includes("m.mokhtari@hecg.fr")) return;

      const dateObj    = msg.getDate();
      const dateStr    = Utilities.formatDate(dateObj, Session.getScriptTimeZone(), "dd/MM/yyyy");
      const heureStr   = Utilities.formatDate(dateObj, Session.getScriptTimeZone(), "HH:mm");
      const toRaw      = msg.getTo() || "";
      const ccRaw      = msg.getCc() || "";
      const subject    = msg.getSubject() || "(Sans objet)";

      // Nettoyage du corps : plain text, sans les lignes de citation >
      let corps = msg.getPlainBody() || "";
      corps = corps.split("\n").filter(function(l) {
        return !l.trim().startsWith(">") && !l.trim().startsWith("On ") && l.trim() !== "";
      }).slice(0, 80).join("\n").trim();
      if (corps.length > 3000) corps = corps.substring(0, 3000) + "\n[...]";

      // Extraction du premier destinataire
      const emailDest = toRaw.split(",")[0].replace(/<|>/g, "").trim().toLowerCase();
      const nomCollab = emailToNom[emailDest] || emailDest;

      // Génération d'un ID unique
      const idMission = "MSN-" + dateObj.getTime() + "-" + Math.floor(Math.random() * 1000);

      sheet.appendRow([
        idMission,   // A: ID
        dateStr,     // B: Date
        heureStr,    // C: Heure
        emailDest,   // D: Email Destinataire
        nomCollab,   // E: Nom Collaborateur
        ccRaw,       // F: CC
        subject,     // G: Objet
        corps,       // H: Corps
        "Attribué",  // I: Statut
        "",          // J: Notes
        new Date()   // K: Date_Maj
      ]);

      nbInseres++;
    });

    // On applique le libellé pour ne plus retraiter ce thread
    thread.addLabel(label);
  });

  console.log("Missions Gmail : " + nbInseres + " mission(s) insérée(s).");
  if (nbInseres > 0) {
    logAction_("Système", "Auto", "Création", "Missions", "Import Gmail", nbInseres + " mission(s) aspirée(s)");
  }
}

// ==========================================
// MISSIONS — HANDLERS API
// ==========================================

/**
 * Renvoie la liste des missions.
 * Admin/MMOK → toutes les missions.
 * Collaborateur → uniquement ses missions (filtrage sur Email_Dest).
 */
// Invalide le cache de handleGetMissions_. La vue admin (toutes les missions) et la vue
// par collaborateur (missions_v1_<email>) ont des clés séparées : on invalide les deux
// concernées par l'écriture (admin + destinataire email si connu).
function _invalidateMissionsCache_(email) {
  bumpEntityCacheVersion_('missions_v1', 'admin');
  if (email) bumpEntityCacheVersion_('missions_v1', String(email).toLowerCase());
}

function handleGetMissions_(p, ss) {
  const isAdmin = p.roleAuteur === "Administrateur" || String(p.emailAuteur || "").toLowerCase() === "m.mokhtari@hecg.fr";
  const cacheEntity = isAdmin ? 'admin' : String(p.emailAuteur || "").toLowerCase();
  // Mise en cache 20s par vue (admin = toutes les missions, sinon par collaborateur).
  return getEntityCachedJsonResponse_('missions_v1', cacheEntity, 20, function() {
  try {
    let sheet;
    try { sheet = getSheetSafe_(ss, "MISSIONS"); }
    catch(e) { return createJsonResponse_({ success: true, data: [] }); }

    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) return createJsonResponse_({ success: true, data: [] });

    const missions = [];
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (!row[0]) continue;

      // Filtrage par collaborateur si non-admin
      if (!isAdmin) {
        const emailDest = String(row[3] || "").toLowerCase();
        const emailUser = String(p.emailAuteur || "").toLowerCase();
        if (emailDest !== emailUser) continue;
      }

      missions.push({
        id:             String(row[0]),
        date:           String(row[1] || ""),
        heure:          String(row[2] || ""),
        email:          String(row[3] || ""),
        collab:         String(row[4] || ""),
        cc:             String(row[5] || ""),
        objet:          String(row[6] || ""),
        corps:          String(row[7] || ""),
        statut:         String(row[8] || "Attribué"),
        notes:          String(row[9] || ""),
        dateMaj:        row[10] ? new Date(row[10]).toLocaleDateString('fr-FR') : "",
        priorite:       row[11] ? Number(row[11]) : 3,
        resume:         String(row[12] || ""),
        emailCreateur:  String(row[13] || "")
      });
    }

    // Plus récentes en premier
    missions.sort(function(a, b) {
      return new Date(b.date.split('/').reverse().join('-')) - new Date(a.date.split('/').reverse().join('-'));
    });

    return createJsonResponse_({ success: true, data: missions });
  } catch(e) {
    return createJsonResponse_({ success: false, message: e.toString() });
  }
  });
}

/**
 * Met à jour le statut d'une mission.
 * Réservé Administrateur ou m.mokhtari@hecg.fr.
 * Statuts valides : Attribué, Clôturé, Annulé, Problématique
 */
function handleUpdateMissionStatus_(p, ss) {
  try {
    const isAdmin    = p.roleAuteur === "Administrateur" || String(p.emailAuteur || "").toLowerCase() === "m.mokhtari@hecg.fr";
    const emailUser  = String(p.emailAuteur || "").toLowerCase();
    const statutsValides = ["Attribué", "Clôturé", "Annulé", "Problématique"];

    if (!statutsValides.includes(p.statut)) {
      return createJsonResponse_({ success: false, message: "Statut invalide : " + p.statut });
    }

    const sheet = getSheetSafe_(ss, "MISSIONS");
    const data  = sheet.getDataRange().getValues();

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(p.id)) {
        const emailCreateur = String(data[i][13] || "").toLowerCase();
        const isCreator     = emailCreateur !== "" && emailCreateur === emailUser;
        if (!isAdmin && !isCreator) {
          return createJsonResponse_({ success: false, message: "Seul le créateur de cette mission ou un administrateur peut modifier son statut." });
        }
        const ancienStatut = String(data[i][8] || "");
        sheet.getRange(i + 1, 9).setValue(p.statut);   // Col I : Statut
        sheet.getRange(i + 1, 11).setValue(new Date()); // Col K : Date_Maj
        logAction_(p.idAuteur, p.roleAuteur, "Modification", "Missions", p.id,
          "Statut : " + ancienStatut + " → " + p.statut + " | " + (data[i][6] || ""));
        // Sync : si mission Clôturée/Annulée → mettre la tâche planning liée à Terminé/Annulé
        if (p.statut === "Clôturé" || p.statut === "Annulé") {
          try {
            var planWs = ss.getSheetByName("PLANNING");
            if (planWs) {
              var planData = planWs.getDataRange().getValues();
              var newPlanStatut = p.statut === "Clôturé" ? "Terminé" : "Annulé";
              for (var pi = 1; pi < planData.length; pi++) {
                if (String(planData[pi][12]||"") === String(p.id)) {
                  planWs.getRange(pi+1, 6).setValue(newPlanStatut); break;
                }
              }
            }
          } catch(eSync) {}
        }
        _invalidateMissionsCache_(data[i][3]);
        return createJsonResponse_({ success: true });
      }
    }
    return createJsonResponse_({ success: false, message: "Mission introuvable." });
  } catch(e) {
    return createJsonResponse_({ success: false, message: e.toString() });
  }
}

/**
 * Ajoute une note à une mission.
 * La note est horodatée et concaténée au contenu existant.
 */
function handleAddMissionNote_(p, ss) {
  try {
    const sheet = getSheetSafe_(ss, "MISSIONS");
    const data  = sheet.getDataRange().getValues();

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(p.id)) {
        const now         = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm");
        const auteur      = p.idAuteur || "?";
        const nouvelleNote = "[" + now + " — " + auteur + "] " + String(p.note || "").trim();
        const notesExist  = String(data[i][9] || "").trim();
        const notesFinal  = notesExist ? notesExist + "\n" + nouvelleNote : nouvelleNote;

        sheet.getRange(i + 1, 10).setValue(notesFinal); // Col J : Notes
        sheet.getRange(i + 1, 11).setValue(new Date()); // Col K : Date_Maj
        logAction_(p.idAuteur, p.roleAuteur, "Création", "Missions", p.id,
          "Note ajoutée sur mission : « " + String(p.note || "").substring(0, 60) + " »");
        _invalidateMissionsCache_(data[i][3]);
        return createJsonResponse_({ success: true });
      }
    }
    return createJsonResponse_({ success: false, message: "Mission introuvable." });
  } catch(e) {
    return createJsonResponse_({ success: false, message: e.toString() });
  }
}

/**
 * Met à jour un champ libre d'une mission (priorite, resume).
 * Autorisé : propriétaire de la mission ou admin.
 */
function handleUpdateMissionField_(p, ss) {
  try {
    const isAdmin = p.roleAuteur === "Administrateur" || String(p.emailAuteur || "").toLowerCase() === "m.mokhtari@hecg.fr";
    const allowed = ['priorite', 'resume'];
    if (!allowed.includes(p.field)) return createJsonResponse_({ success: false, message: "Champ non autorisé." });
    const colMap = { priorite: 12, resume: 13 }; // col L, M (1-indexed)
    const col = colMap[p.field];

    const sheet = getSheetSafe_(ss, "MISSIONS");
    const data  = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) !== String(p.id)) continue;
      const emailDest = String(data[i][3] || "").toLowerCase();
      const emailUser = String(p.emailAuteur || "").toLowerCase();
      if (!isAdmin && emailDest !== emailUser) return createJsonResponse_({ success: false, message: "Accès refusé." });
      sheet.getRange(i+1, col).setValue(p.field === 'priorite' ? Number(p.val) : String(p.val));
      sheet.getRange(i+1, 11).setValue(new Date());
      _invalidateMissionsCache_(data[i][3]);
      return createJsonResponse_({ success: true });
    }
    return createJsonResponse_({ success: false, message: "Mission introuvable." });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

/**
 * Création manuelle d'une mission.
 * Tout utilisateur peut créer pour lui-même.
 * m.mokhtari@hecg.fr / Administrateur peut créer pour n'importe qui.
 */
function handleAddMission_(p, ss) {
  try {
    const isAdmin = p.roleAuteur === "Administrateur" || String(p.emailAuteur || "").toLowerCase() === "m.mokhtari@hecg.fr";
    let emailDest = String(p.emailDest || p.emailAuteur || "").toLowerCase();
    let nomCollab = String(p.nomCollab || p.idAuteur || "");
    if (!isAdmin) { emailDest = String(p.emailAuteur || "").toLowerCase(); nomCollab = p.idAuteur || ""; }

    const sheet = getSheetSafe_(ss, "MISSIONS");
    const now   = new Date();
    const id    = "M" + now.getTime();
    sheet.appendRow([
      id,
      Utilities.formatDate(now, Session.getScriptTimeZone(), "dd/MM/yyyy"),
      Utilities.formatDate(now, Session.getScriptTimeZone(), "HH:mm"),
      emailDest,
      nomCollab,
      String(p.cc || ""),
      String(p.objet || ""),
      String(p.corps || ""),
      "Attribué",
      "",
      now,
      Number(p.priorite || 3),
      String(p.resume || ""),
      String(p.emailAuteur || "")
    ]);
    logAction_(p.idAuteur, p.roleAuteur, "Création", "Missions", id,
      "Mission manuelle : " + String(p.objet || "").substring(0,80) + " | Pour : " + nomCollab);
    _invalidateMissionsCache_(emailDest);
    return createJsonResponse_({ success: true, id: id });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

/**
 * Déclenche l'aspiration Gmail à la demande depuis l'UI.
 * Réservé Administrateur / m.mokhtari@hecg.fr.
 * Retourne le nombre de missions insérées et la liste des objets trouvés.
 */
function handleAspirerMissionsNow_(p, ss) {
  try {
    const isAdmin = p.roleAuteur === "Administrateur" ||
                    String(p.emailAuteur || "").toLowerCase() === "m.mokhtari@hecg.fr";
    if (!isAdmin) return createJsonResponse_({ success: false, message: "Accès refusé." });

    // IMPORTANT : ne JAMAIS exécuter l'aspiration Gmail en synchrone dans un doPost.
    // GmailApp.search() sur toute la boîte "envoyés" n'est pas plafonné en temps et peut
    // à lui seul prendre plusieurs minutes ; combiné à la boucle (plafonnée à 4 min), le
    // doPost peut alors flirter avec la limite absolue de 6 minutes d'Apps Script. Quand
    // cette limite est dépassée, Google tue l'exécution et renvoie une page d'erreur HTML
    // au lieu du JSON attendu — d'où les "Unexpected token '<'" côté navigateur, et le
    // créneau d'exécution reste bloqué tout ce temps pour les autres utilisateurs.
    // On délègue donc le travail réel à un trigger ponctuel et on répond immédiatement.
    ScriptApp.newTrigger('aspirerMissionsGmail').timeBased().after(1000).create();
    return createJsonResponse_({
      success: true,
      async: true,
      message: "Aspiration lancée en arrière-plan. Les nouvelles missions apparaîtront dans une minute ou deux."
    });
  } catch(e) {
    return createJsonResponse_({ success: false, message: e.toString() });
  }
}

// Normalise un objet mail pour la déduplication : retire Re:/Fwd:/Tr: et met en minuscules
function normaliserObjetMission_(s) {
  return String(s || "").replace(/^(re|fw|fwd|tr|réf|ref)\s*:\s*/gi, "").trim().toLowerCase();
}

/**
 * Version de l'aspiration qui retourne un objet { nb, objets[] } au lieu de juste logger.
 * Partage toute la logique avec aspirerMissionsGmail().
 */
function aspirerMissionsGmailAvecRetour_(ss) {
  if (!ss) ss = SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ");

  let sheet;
  try { sheet = getSheetSafe_(ss, "MISSIONS"); }
  catch(e) {
    sheet = ss.insertSheet("MISSIONS");
    sheet.appendRow(["ID","Date","Heure","Email_Dest","Nom_Collab","CC","Objet","Corps","Statut","Notes","Date_Maj","Gmail_ID"]);
    sheet.setFrozenRows(1);
    sheet.getRange("1:1").setFontWeight("bold");
  }

  // Ajoute l'en-tête Gmail_ID (col L) si la feuille existait sans cette colonne
  const headerRow = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  if (!headerRow.includes("Gmail_ID")) {
    sheet.getRange(1, sheet.getLastColumn() + 1).setValue("Gmail_ID");
  }

  const LABEL_NAME = "Mission_Traitee";
  let label = GmailApp.getUserLabelByName(LABEL_NAME);
  if (!label) label = GmailApp.createLabel(LABEL_NAME);

  // Référentiel Personnel email → Nom
  const dPerso = getPersonnelDataCached_(ss);
  const emailToNom = {};
  for (let i = 1; i < dPerso.length; i++) {
    const email = String(dPerso[i][6] || "").trim().toLowerCase();
    if (email) emailToNom[email] = (dPerso[i][2] + " " + dPerso[i][1]).trim();
  }

  // Boîte envoyée uniquement, lus et non lus, tous hashtags mission
  const query = 'in:sent (#mission OR #missions OR #Mission OR #MMOK)';
  const threads = GmailApp.search(query, 0, 500);

  // Index des doublons : ID Gmail (col L, index 11) pour les nouveaux enregistrements
  // + fallback emailDest|objet_normalisé (col D+G) pour les anciens sans Gmail_ID
  const existingData = sheet.getDataRange().getValues();
  const existingKeys = new Set();
  for (let i = 1; i < existingData.length; i++) {
    const gmailId = String(existingData[i][11] || "").trim();
    if (gmailId) {
      existingKeys.add(gmailId);
    } else {
      existingKeys.add(String(existingData[i][3]).toLowerCase() + '|' + normaliserObjetMission_(String(existingData[i][6] || "")));
    }
  }

  let nbInseres = 0;
  const objetsInseres = [];
  const START_TIME = Date.now();
  const MAX_MS = 240000; // 4 min max (limite Apps Script = 6 min)

  threads.forEach(function(thread) {
    if (Date.now() - START_TIME > MAX_MS) return; // stoppe si trop long
    const messages = thread.getMessages();
    let threadHasNew = false;

    messages.forEach(function(msg) {
      if (Date.now() - START_TIME > MAX_MS) return; // stoppe si trop long
      const rawBody = msg.getPlainBody() || "";

      // Vérification stricte : le hashtag doit être dans le corps brut (hors citations)
      const bodyLines = rawBody.split("\n").filter(function(l) {
        return l.trim() !== "" && !l.trim().startsWith(">") && !l.trim().startsWith("On ");
      }).join("\n");
      if (!/#missions?/i.test(bodyLines) && !/#MMOK/.test(bodyLines)) return;

      const dateObj  = msg.getDate();
      const dateStr  = Utilities.formatDate(dateObj, Session.getScriptTimeZone(), "dd/MM/yyyy");
      const heureStr = Utilities.formatDate(dateObj, Session.getScriptTimeZone(), "HH:mm");
      const toRaw    = msg.getTo() || "";
      const emailDest = toRaw.split(",")[0].replace(/[<>]/g, "").replace(/.*\s/, "").trim().toLowerCase();
      const subject   = msg.getSubject() || "(Sans objet)";

      // Déduplication par message ID Gmail (évite les doublons sur relances multiples)
      const dupKey = msg.getId();
      if (existingKeys.has(dupKey)) return;
      existingKeys.add(dupKey);

      const ccRaw  = msg.getCc() || "";

      // Nettoyage corps : supprime les citations et lignes vides
      let corps = bodyLines.split("\n").slice(0, 80).join("\n").trim();
      if (corps.length > 3000) corps = corps.substring(0, 3000) + "\n[...]";

      const nomCollab = emailToNom[emailDest] || emailDest;
      const idMission = "MSN-" + dateObj.getTime() + "-" + Math.floor(Math.random() * 1000);

      sheet.appendRow(_sansFormule_([idMission, dateStr, heureStr, emailDest, nomCollab, ccRaw, subject, corps, "Attribué", "", new Date(), msg.getId(), "", SENDER_EMAIL]));
      nbInseres++;
      threadHasNew = true;
      objetsInseres.push(subject);
    });

    if (threadHasNew) thread.addLabel(label);
  });

  if (nbInseres > 0) {
    logAction_("Système", "Auto", "Création", "Missions", "Import Gmail", nbInseres + " mission(s) aspirée(s) : " + objetsInseres.join(" | "));
  }
  return { nb: nbInseres, objets: objetsInseres };
}

// Réécrit aspirerMissionsGmail pour déléguer à la version avec retour
function aspirerMissionsGmail() {
  aspirerMissionsGmailAvecRetour_(null);
}

/**
 * À exécuter UNE SEULE FOIS depuis l'éditeur Apps Script.
 * Installe un trigger automatique toutes les 30 minutes pour les missions.
 */
function creerTriggerMissions() {
  // Supprime l'ancien trigger missions s'il existe
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === "aspirerMissionsGmail") ScriptApp.deleteTrigger(t);
  });
  // Crée le nouveau : toutes les 30 minutes
  ScriptApp.newTrigger("aspirerMissionsGmail")
    .timeBased()
    .everyMinutes(30)
    .create();
  console.log("Trigger missions créé : toutes les 30 minutes.");
}

/**
 * Crée une mission dans l'onglet MISSIONS depuis une alerte (partenaire ou étudiant)
 * quand le message contient #MMOK, #mission ou #Mission.
 * Retourne l'ID de la mission créée, ou null si aucun hashtag détecté.
 */
function creerMissionDepuisAlerte_(ss, p, typeAlerte, idCible) {
  const msg = String(p.message || p.msg || "");
  if (!/#MMOK|#[Mm]ission/.test(msg)) return null;

  let sheet;
  try { sheet = getSheetSafe_(ss, "MISSIONS"); }
  catch(e) {
    sheet = ss.insertSheet("MISSIONS");
    sheet.appendRow(["ID","Date","Heure","Email_Dest","Nom_Collab","CC","Objet","Corps","Statut","Notes","Date_Maj"]);
    sheet.setFrozenRows(1);
    sheet.getRange("1:1").setFontWeight("bold");
  }

  const emailDest = String(p.destinataire || "m.mokhtari@hecg.fr").trim().toLowerCase();
  let nomCollab = emailDest;
  try {
    const dPerso = getPersonnelDataCached_(ss);
    for (let i = 1; i < dPerso.length; i++) {
      if (String(dPerso[i][6] || "").trim().toLowerCase() === emailDest) {
        nomCollab = (String(dPerso[i][2] || "") + " " + String(dPerso[i][1] || "")).trim();
        break;
      }
    }
  } catch(eP) {}

  const now      = new Date();
  const dateStr  = Utilities.formatDate(now, Session.getScriptTimeZone(), "dd/MM/yyyy");
  const heureStr = Utilities.formatDate(now, Session.getScriptTimeZone(), "HH:mm");
  const idMission = "MSN-" + now.getTime() + "-" + Math.floor(Math.random() * 1000);
  const texteObjet = msg.replace(/#MMOK|#[Mm]issions?/g, "").trim().substring(0, 60);
  const objet = typeAlerte + " [" + idCible + "]" + (texteObjet ? " – " + texteObjet : "");

  sheet.appendRow([idMission, dateStr, heureStr, emailDest, nomCollab, "", objet, msg, "Attribué", "", now, "", "", String(p.emailAuteur || "")]);
  logAction_(p.idAuteur || "Système", p.roleAuteur || "Auto", "Création", "Missions", idCible,
    "Mission créée via alerte " + typeAlerte + " : « " + objet.substring(0, 80) + " »");
  return idMission;
}

// ==========================================
// IMPORT ONE-SHOT — HISTORIQUE NOTES
// ==========================================
/**
 * Migre les notes depuis IMPORTS_NOTES et IMPORTS_NOTESBTS vers NOTES_EXAMENS.
 * À exécuter UNE SEULE FOIS manuellement depuis l'éditeur Apps Script.
 * Ne pas ajouter à un trigger.
 */
function importerHistoriqueNotes_() {
  const ss = SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ");

  // --- 1. Référentiel ETUDIANTS : Prénom (col C, idx 2) + Nom (col D, idx 3) → id_etu (col A, idx 0) ---
  const dataEtu = getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues();
  const etuMap  = {};
  for (let i = 1; i < dataEtu.length; i++) {
    const id     = String(dataEtu[i][0] || "").trim();
    const prenom = String(dataEtu[i][2] || "").trim().toLowerCase().replace(/\s+/g, " ");
    const nom    = String(dataEtu[i][3] || "").trim().toLowerCase().replace(/\s+/g, " ");
    if (!id || (!prenom && !nom)) continue;
    const k1 = (prenom + " " + nom).trim();
    const k2 = (nom    + " " + prenom).trim();
    if (k1) etuMap[k1] = id;
    if (k2 && k2 !== k1) etuMap[k2] = id;
  }

  // --- 2. Référentiel_matieres : Diplome (col A, idx 0) + Matiere (col B, idx 1) → Coefficient (col D, idx 3) ---
  const dataRef = getSheetSafe_(ss, "Referentiel_matieres").getDataRange().getValues();
  const refMap  = {};
  for (let i = 1; i < dataRef.length; i++) {
    const dip = String(dataRef[i][0] || "").trim().toLowerCase();
    const mat = String(dataRef[i][1] || "").trim().toLowerCase();
    if (!dip || !mat) continue;
    const coeffRaw = dataRef[i][3];
    refMap[dip + "|" + mat] = (coeffRaw !== "" && coeffRaw !== null && coeffRaw !== undefined)
      ? Number(coeffRaw)
      : null;
  }

  // --- 3. Feuille cible NOTES_EXAMENS ---
  let wsNotes;
  try {
    wsNotes = getSheetSafe_(ss, "NOTES_EXAMENS");
  } catch(e) {
    wsNotes = ss.insertSheet("NOTES_EXAMENS");
    wsNotes.appendRow(["ID_Note","ID_Etudiant","Nom_Prenom","Classe","Annee_Obtention",
                       "Matiere","Note","Coefficient","Points","Resultat_Global",
                       "Sujet_Memoire","Referent_Memoire"]);
    wsNotes.setFrozenRows(1);
    wsNotes.getRange("1:1").setFontWeight("bold");
  }

  const existingRows = wsNotes.getLastRow() - 1; // hors en-tête
  if (existingRows > 0) {
    console.log("⚠️  NOTES_EXAMENS contient déjà " + existingRows + " ligne(s). L'import va AJOUTER à la suite.");
  }

  // --- 4. Dépivotage des onglets sources ---
  const SOURCES       = ["IMPORTS_NOTES", "IMPORTS_NOTESBTS"];
  const notFoundEtu   = new Set();
  const notFoundRef   = new Set();
  const rowsToInsert  = [];
  let   cpt           = 0;

  SOURCES.forEach(function(nomOnglet) {
    let wsImport;
    try {
      wsImport = getSheetSafe_(ss, nomOnglet);
    } catch(e) {
      console.log("⚠️  Onglet introuvable : " + nomOnglet + " → ignoré.");
      return;
    }

    const data = wsImport.getDataRange().getValues();
    if (data.length < 2) {
      console.log("ℹ️  Onglet " + nomOnglet + " : aucune donnée.");
      return;
    }

    const headers    = data[0]; // Ligne 1 : index 0-2 = métadonnées, index 3+ = matières
    let   nbEtuTraites = 0;

    for (let i = 1; i < data.length; i++) {
      const row          = data[i];
      const nomPrenomRaw = String(row[0] || "").trim();
      const diplome      = String(row[1] || "").trim();
      const annee        = String(row[2] || "").trim();
      if (!nomPrenomRaw) continue;
      nbEtuTraites++;

      // Recherche de l'ID étudiant (essai clé "prénom nom" et "nom prénom")
      const searchKey = nomPrenomRaw.toLowerCase().replace(/\s+/g, " ");
      const idEtu     = etuMap[searchKey] || "";
      if (!idEtu) notFoundEtu.add(nomPrenomRaw);

      const diplomeKey = diplome.toLowerCase().trim();

      // Dépivotage : colonnes de notes à partir de l'index 3
      for (let j = 3; j < headers.length; j++) {
        const matiere = String(headers[j] || "").trim();
        if (!matiere) continue;

        const cellVal = row[j];
        if (cellVal === "" || cellVal === null || cellVal === undefined) continue;
        const note = parseFloat(cellVal);
        if (isNaN(note)) continue;

        // Recherche du coefficient
        const refKey  = diplomeKey + "|" + matiere.toLowerCase().trim();
        const hasCoef = (refKey in refMap);
        const coeff   = hasCoef ? refMap[refKey] : null;
        if (!hasCoef) notFoundRef.add(diplome + " | " + matiere);

        const points = (coeff !== null && coeff !== undefined)
          ? Math.round(note * coeff * 100) / 100
          : "";

        rowsToInsert.push([
          "NOT-" + Date.now() + "-" + (++cpt), // ID_Note unique
          idEtu,
          nomPrenomRaw,
          diplome,
          annee,
          matiere,
          note,
          (coeff !== null && coeff !== undefined) ? coeff : "",
          points,
          "", // Resultat_Global
          "", // Sujet_Memoire
          ""  // Referent_Memoire
        ]);
      }
    }
    console.log("✅ " + nomOnglet + " : " + nbEtuTraites + " étudiant(s) traité(s).");
  });

  // --- 5. Insertion en batch (1 seul appel API) ---
  if (rowsToInsert.length > 0) {
    wsNotes.getRange(wsNotes.getLastRow() + 1, 1, rowsToInsert.length, 12).setValues(rowsToInsert);
  }

  // --- 6. Rapport final dans la console ---
  console.log("==================================================");
  console.log("IMPORT TERMINÉ — " + rowsToInsert.length + " note(s) insérée(s) dans NOTES_EXAMENS");
  console.log("==================================================");

  if (notFoundEtu.size > 0) {
    console.log("❌ ÉTUDIANTS NON TROUVÉS dans ETUDIANTS (" + notFoundEtu.size + ") :");
    notFoundEtu.forEach(function(n) { console.log("   • " + n); });
    console.log("   → Vérifiez la casse / orthographe dans les onglets IMPORT (col A)");
    console.log("   → Ces lignes ont quand même été insérées avec ID_Etudiant vide.");
  } else {
    console.log("✅ Tous les étudiants ont été trouvés.");
  }

  if (notFoundRef.size > 0) {
    console.log("❌ MATIÈRES NON TROUVÉES dans Referentiel_matieres (" + notFoundRef.size + ") :");
    notFoundRef.forEach(function(m) { console.log("   • " + m); });
    console.log("   → Vérifiez le couple Diplome/Matiere dans Referentiel_matieres.");
    console.log("   → Ces notes ont été insérées avec Coefficient et Points vides.");
  } else {
    console.log("✅ Toutes les matières ont été trouvées.");
  }
  console.log("==================================================");
}

// ==========================================
// VIE SCOLAIRE — RÉFÉRENTIEL MATIÈRES
// ==========================================

function handleGetReferentielMatieres_(p, ss) {
  // Mise en cache 300s : feuille éditée à la main dans le classeur (aucun écrivain
  // dans l'appli), même profil que getPersonnelDataCached_.
  return getCachedJsonResponse_('referentiel_matieres_v3', 300, function() {
  try {
    const data = getSheetSafe_(ss, "Referentiel_matieres").getDataRange().getValues();
    const result = {};
    for (let i = 1; i < data.length; i++) {
      const dip  = String(data[i][0] || "").trim();
      const mat  = String(data[i][1] || "").trim();
      const type = String(data[i][2] || "principale").trim();
      const coef = parseFloat(data[i][3]) || 1;
      if (!dip || !mat) continue;
      if (!result[dip]) result[dip] = [];
      result[dip].push({ matiere: mat, type: type, coeff: coef });
    }
    return createJsonResponse_({ success: true, data: result });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
  });
}

// ==========================================
// VIE SCOLAIRE — NOTES EXAMENS
// ==========================================

function handleGetNotes_(p, ss) {
  try {
    const data = getSheetSafe_(ss, "NOTES_EXAMENS").getDataRange().getValues();
    const notes = [];
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (!row[0]) continue;
      if (p.idEtu    && String(row[1]).trim() !== String(p.idEtu).trim())   continue;
      if (p.classe   && String(row[3]).trim() !== p.classe)    continue;
      if (p.annee    && String(row[4]).trim() !== p.annee)     continue;
      // maxAnnee : pour DCG/DSCG cumulatif — inclut toutes les années <= maxAnnee
      if (p.maxAnnee && p.maxAnnee !== '' && String(row[4]).trim() > p.maxAnnee) continue;
      if (p.diplome && String(row[3]) !== "") {
        const rc = String(row[3]).toUpperCase();
        const dc = p.diplome.toUpperCase();
        // Correspondance normale (ex: "BTS CG 1" ⊃ "BTS CG") ou BTS générique ("BTS 1" pour "BTS CG")
        if (!rc.includes(dc) && !(dc.startsWith('BTS') && rc.startsWith('BTS'))) continue;
      }
      const rawNote = String(row[6]||"").trim();
      const noteVal = rawNote === "" ? null : (rawNote.toUpperCase() === "NE" ? "NE" : parseFloat(rawNote));
      const classeVal = String(row[3]);
      const effectiveClasse = (!classeVal.trim() && p.diplome) ? p.diplome : classeVal;
      notes.push({ id: String(row[0]), idEtu: String(row[1]), nomPrenom: String(row[2]),
        classe: effectiveClasse, annee: String(row[4]), matiere: String(row[5]),
        note: noteVal,
        coeff: row[7] !== "" ? parseFloat(row[7]) : null,
        points: (noteVal !== null && noteVal !== "NE" && row[8] !== "") ? parseFloat(row[8]) : null,
        resultat: String(row[9] || ""), sujetMemoire: String(row[10] || ""),
        referentMemoire: String(row[11] || "") });
    }
    return createJsonResponse_({ success: true, data: notes });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleSaveNote_(p, ss) {
  try {
    if (p.vieScRole !== "Super-admin" && p.vieScRole !== "Pédagogie")
      return createJsonResponse_({ success: false, message: "Accès refusé." });
    const ws   = getSheetSafe_(ss, "NOTES_EXAMENS");
    const data = ws.getDataRange().getValues();
    const rawN = (p.note !== "" && p.note !== null && p.note !== undefined) ? String(p.note).trim() : "";
    const isNE = rawN.toUpperCase() === "NE";
    const note  = rawN === "" ? null : (isNE ? "NE" : parseFloat(rawN));
    const coeff = (p.coeff !== "" && p.coeff !== null && p.coeff !== undefined) ? parseFloat(p.coeff) : null;
    const points = (note !== null && !isNE && coeff !== null) ? Math.round(parseFloat(note) * coeff * 100) / 100 : null;
    if (p.id) {
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][0]) !== String(p.id)) continue;
        if (note  !== null) ws.getRange(i+1,7).setValue(note);
        if (coeff !== null) ws.getRange(i+1,8).setValue(coeff);
        if (points !== null) ws.getRange(i+1,9).setValue(points);
        else if (isNE) ws.getRange(i+1,9).setValue(0);
        if (p.sujetMemoire    !== undefined) ws.getRange(i+1,11).setValue(p.sujetMemoire || "");
        if (p.referentMemoire !== undefined) ws.getRange(i+1,12).setValue(p.referentMemoire || "");
        logAction_(p.emailAuteur||"?", p.vieScRole||"?", "Modification", "Vie scolaire", p.id, "Note: "+p.matiere+" = "+note);
        return createJsonResponse_({ success: true });
      }
      return createJsonResponse_({ success: false, message: "Note introuvable." });
    }
    const id = "NOT-" + new Date().getTime() + "-" + Math.floor(Math.random()*1000);
    ws.appendRow([id, p.idEtu||"", p.nomPrenom||"", p.classe||"", p.annee||"", p.matiere||"",
      note ?? "", coeff ?? "", points ?? "", "", p.sujetMemoire||"", p.referentMemoire||""]);
    logAction_(p.emailAuteur||"?", p.vieScRole||"?", "Création", "Vie scolaire", id,
      (p.nomPrenom||"?") + " — " + (p.matiere||"?") + " = " + note + "/20");
    return createJsonResponse_({ success: true, id: id });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleDeleteNote_(p, ss) {
  try {
    if (p.vieScRole !== "Super-admin") return createJsonResponse_({ success: false, message: "Accès refusé." });
    const ws = getSheetSafe_(ss, "NOTES_EXAMENS"); const data = ws.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(p.id)) {
        ws.deleteRow(i + 1);
        logAction_(p.emailAuteur||"?", "Super-admin", "Suppression", "Vie scolaire", p.id, "Note supprimée");
        return createJsonResponse_({ success: true });
      }
    }
    return createJsonResponse_({ success: false, message: "Introuvable." });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleUpdateResultatNote_(p, ss) {
  try {
    if (p.vieScRole !== "Super-admin" && p.vieScRole !== "Pédagogie")
      return createJsonResponse_({ success: false, message: "Accès refusé." });
    const ws   = getSheetSafe_(ss, "NOTES_EXAMENS");
    const data = ws.getDataRange().getValues();
    let ancienResultat = ""; let found = false;
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][1]) !== String(p.idEtu) || String(data[i][4]) !== String(p.annee)) continue;
      if (p.diplome && !String(data[i][3]).toUpperCase().includes(String(p.diplome).toUpperCase())) continue;
      if (!ancienResultat) ancienResultat = String(data[i][9] || "");
      ws.getRange(i+1, 10).setValue(p.resultat);
      found = true;
    }
    if (!found) return createJsonResponse_({ success: false, message: "Aucune note trouvée." });
    // Historique
    let wsH;
    try { wsH = getSheetSafe_(ss, "NOTES_HISTORIQUE_STATUT"); }
    catch(e) {
      wsH = ss.insertSheet("NOTES_HISTORIQUE_STATUT");
      wsH.appendRow(["ID","Date","Heure","ID_Etudiant","Nom_Prenom","Diplome","Annee","Ancien_Statut","Nouveau_Statut","Auteur"]);
      wsH.setFrozenRows(1); wsH.getRange("1:1").setFontWeight("bold");
    }
    const now = new Date();
    wsH.appendRow(["HST-"+now.getTime(),
      Utilities.formatDate(now, Session.getScriptTimeZone(), "dd/MM/yyyy"),
      Utilities.formatDate(now, Session.getScriptTimeZone(), "HH:mm"),
      p.idEtu, p.nomPrenom||"", p.diplome||"", p.annee, ancienResultat, p.resultat, p.emailAuteur||"?"]);
    logAction_(p.emailAuteur||"?", p.vieScRole||"?", "Modification", "Vie scolaire", p.idEtu,
      "Résultat: "+ancienResultat+" → "+p.resultat+" ("+p.diplome+" "+p.annee+")");
    return createJsonResponse_({ success: true });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleGetHistoriqueStatutNotes_(p, ss) {
  try {
    let wsH; try { wsH = getSheetSafe_(ss, "NOTES_HISTORIQUE_STATUT"); } catch(e) { return createJsonResponse_({ success: true, data: [] }); }
    const data = wsH.getDataRange().getValues(); const hist = [];
    for (let i = 1; i < data.length; i++) {
      if (!data[i][0]) continue;
      if (p.idEtu && String(data[i][3]) !== String(p.idEtu)) continue;
      hist.push({ id: data[i][0], date: data[i][1], heure: data[i][2], idEtu: data[i][3],
        nomPrenom: data[i][4], diplome: data[i][5], annee: data[i][6],
        ancienStatut: data[i][7], nouveauStatut: data[i][8], auteur: data[i][9] });
    }
    return createJsonResponse_({ success: true, data: hist });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleGetStatsNotes_(p, ss) {
  try {
    const dataN = getSheetSafe_(ss, "NOTES_EXAMENS").getDataRange().getValues();
    const dataR = getSheetSafe_(ss, "Referentiel_matieres").getDataRange().getValues();
    const refMap = {};
    for (var i = 1; i < dataR.length; i++) {
      var rk   = String(dataR[i][0]||"").trim().toLowerCase() + "|" + String(dataR[i][1]||"").trim().toLowerCase();
      var type = String(dataR[i][2]||"principale").trim().toLowerCase();
      var coef = parseFloat(dataR[i][3]) || 1;
      refMap[rk] = { coeff: coef, type: type };
    }
    var diplome = (p.diplome||"").toLowerCase();
    var isDCG   = diplome.startsWith("dcg") && !diplome.startsWith("dscg");
    var isDSCG  = diplome.startsWith("dscg");
    var isBTS   = diplome.startsWith("bts");
    var annee   = String(p.annee||"").trim();

    // Collecte des notes
    // Pour DCG/DSCG : cumulatif (toutes années <= annee) + meilleure note par UE
    var byEtu = {};
    for (var i = 1; i < dataN.length; i++) {
      var row = dataN[i]; if (!row[0]) continue;
      var rowAnnee = String(row[4]).trim();
      if (p.diplome && !String(row[3]).toLowerCase().includes(diplome)) continue;
      if (p.classe  && String(row[3]).trim() !== p.classe) continue;
      // Filtre année : exact pour BTS, cumulatif pour DCG
      if (isBTS && annee && rowAnnee !== annee) continue;
      if ((isDCG||isDSCG) && annee && rowAnnee > annee) continue;
      var idEtu = String(row[1]); var mat = String(row[5]).trim();
      var rawNote = String(row[6]||"").trim();
      var note = rawNote === "" ? null : (rawNote.toUpperCase() === "NE" ? "NE" : parseFloat(rawNote));
      if (!byEtu[idEtu]) byEtu[idEtu] = { nomPrenom: row[2], classe: row[3], annee: rowAnnee, notesByUE: {}, resultat: "", lastAnnee: "" };
      if (rowAnnee >= byEtu[idEtu].lastAnnee) { byEtu[idEtu].classe = row[3]; byEtu[idEtu].annee = rowAnnee; byEtu[idEtu].lastAnnee = rowAnnee; }
      if (row[9]) byEtu[idEtu].resultat = String(row[9]);
      var storedCoeff = parseFloat(row[7]) || 1;
      // Pour DCG/DSCG : garder la meilleure note par UE (NE = dispensé, compte si pas de note numérique)
      // Clé normalisée : "UE 2 - Droit..." et "UE 2" → même clé pour éviter les doublons inter-années
      if (isDCG||isDSCG) {
        var kue = normMatiere_(mat);
        var existing = byEtu[idEtu].notesByUE[kue];
        if (!existing) {
          byEtu[idEtu].notesByUE[kue] = { mat: mat, note: note, coeff: storedCoeff };
        } else if (note !== null && note !== "NE" && (existing.note === null || existing.note === "NE" || note > existing.note)) {
          byEtu[idEtu].notesByUE[kue] = { mat: mat, note: note, coeff: storedCoeff };
        }
        // Si déjà une note numérique on ne remplace pas par NE
      } else {
        byEtu[idEtu].notesByUE[mat.toLowerCase()] = { mat: mat, note: note, coeff: storedCoeff };
      }
    }

    var students = [];
    Object.keys(byEtu).forEach(function(idEtu) {
      var etu = byEtu[idEtu];
      var tp=0, tc=0, pp=0, cp=0, tpGen=0, tcGen=0;
      var tpOk=0, ueOk=0, ueTotal=0;
      var ueElim=0, ueRecu=0;
      Object.keys(etu.notesByUE).forEach(function(kue) {
        var entry = etu.notesByUE[kue]; var note = entry.note;
        if (note === null) return;
        // NE = dispensé par équivalence : compte comme UE validée, ne compte pas dans les points
        if (note === "NE") {
          ueTotal++; ueOk++;
          return;
        }
        if (isNaN(note)) return;
        var rk = diplome + "|" + kue; var ref = refMap[rk];
        if (!ref) {
          if (isDCG||isDSCG) ref = { coeff:1, type:"principale" };
          else if (isBTS) {
            // Matière BTS absente du référentiel : inclure dans la moyenne générale avec le coeff sauvegardé
            // coeff=0 → note informative (ex: Rattrapage), ne compte pas dans la moyenne
            var sc = entry.coeff;
            if (!sc) return;
            tp += note * sc; tc += sc; ueTotal++;
            return;
          } else return;
        }
        if (ref.type === "autre") return;
        tp += note * ref.coeff; tc += ref.coeff; ueTotal++;
        if (isBTS && /^E[5-8]\b/i.test(entry.mat.trim())) { pp += note * ref.coeff; cp += ref.coeff; }
        if (ref.type === "generale") { tpGen += note * ref.coeff; tcGen += ref.coeff; }
        if (isDCG||isDSCG) {
          if (note >= 10) ueOk++;
          else if (note >= 6) ueRecu++;
          else ueElim++;
        }
      });
      var moyGen = tc > 0 ? Math.round(tp/tc*100)/100 : null;
      var moyPro = cp > 0 ? Math.round(pp/cp*100)/100 : null;
      var moyGeneral = tcGen > 0 ? Math.round(tpGen/tcGen*100)/100 : null;
      // Différentiel DCG : total points obtenus - nb_UE NOTÉES * 10 (les UE en NE/dispense
      // ne rapportent aucun point et ne doivent donc pas non plus être comptées dans la base,
      // sinon le différentiel devient incohérent avec la moyenne — cf. tc, même dénominateur que moyGen)
      var diff = null;
      if (isBTS && moyGen !== null) diff = Math.round((moyGen-10)*100)/100;
      else if ((isDCG||isDSCG) && tc > 0) diff = Math.round((tp - tc*10)*100)/100;
      var nbUEObl = isDCG ? 13 : (isDSCG ? 7 : 0);   // DSCG : UE 1-7 obligatoires (6 Anglais, 7 Mémoire), UE 8 LV2 facultative
      // Résultat automatique
      var resultatAuto = "";
      if (isBTS && moyGen !== null) {
        if (moyGen >= 10) resultatAuto = "Admis";
        else if (moyGen >= 8 && moyPro !== null && moyPro >= 10) resultatAuto = "Rattrapage";
        else resultatAuto = "Recalé";
      } else if (isDCG||isDSCG) {
        // DCG/DSCG : Admis si moy ≥ 10 ET aucune UE éliminatoire (note < 6)
        // Sinon Recalé dans tous les autres cas (moy < 10 ou au moins une UE éliminatoire)
        if (ueTotal >= nbUEObl) {
          resultatAuto = (moyGen !== null && moyGen >= 10 && ueElim === 0) ? "Admis" : "Recalé";
        } else {
          resultatAuto = "En cours";
        }
      }
      // Pour DCG stats : n'inclure que les étudiants ayant toutes leurs UE dans l'année sélectionnée
      if ((isDCG||isDSCG) && ueTotal < nbUEObl) return; // pas encore 13 UE
      if ((isDCG||isDSCG) && annee && etu.lastAnnee !== annee) return; // dernière saisie pas sur cette année
      students.push({ idEtu: idEtu, nomPrenom: etu.nomPrenom, classe: etu.classe, annee: etu.annee,
        moyGen: moyGen, moyPro: moyPro, moyGeneral: moyGeneral,
        totalPoints: Math.round(tp*100)/100, totalCoeff: tc,
        differentiels: diff, ueTotal: ueTotal, ueOk: ueOk, ueElim: ueElim, ueRecu: ueRecu,
        resultatAuto: resultatAuto, resultatManuel: etu.resultat, rang: 0 });
    });
    students.sort(function(a,b){ return (b.moyGen||0) - (a.moyGen||0); });
    students.forEach(function(s,i){ s.rang = i+1; });
    var wm = students.filter(function(s){ return s.moyGen !== null; });
    var nbT = wm.length;
    var getRes = function(s){ return s.resultatManuel || s.resultatAuto; };
    var nbA   = wm.filter(function(s){ return getRes(s)==="Admis"; }).length;
    var nbR   = wm.filter(function(s){ return getRes(s)==="Rattrapage"; }).length;
    var nbRec = wm.filter(function(s){ return ["Recalé","Non admis"].includes(getRes(s)); }).length;
    var moys  = wm.map(function(s){ return s.moyGen; });
    var moy   = nbT > 0 ? moys.reduce(function(a,b){ return a+b; },0)/nbT : 0;
    var ec    = nbT > 0 ? Math.sqrt(moys.reduce(function(a,b){ return a+Math.pow(b-moy,2); },0)/nbT) : 0;
    var ns10  = moys.filter(function(n){ return n>=10; }).length;
    return createJsonResponse_({ success: true, students: students, promo: {
      nbTotal: nbT, nbAdmis: nbA, nbRattrapage: nbR, nbRecale: nbRec,
      moyenne: Math.round(moy*100)/100, noteMax: moys.length?Math.max.apply(null,moys):0,
      noteMin: moys.length?Math.min.apply(null,moys):0, ecartType: Math.round(ec*100)/100,
      nbSup10: ns10, nbInf10: nbT-ns10,
      pcSup10: nbT>0?Math.round(ns10/nbT*100):0, tauxReussite: nbT>0?Math.round(nbA/nbT*100):0 }});
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// ==========================================
// VIE SCOLAIRE — CLASSES INFO
// ==========================================

function handleGetClassesInfo_(p, ss) {
  try {
    const data = getSheetSafe_(ss, "CLASSES_INFO").getDataRange().getValues(); const rows = [];
    for (let i = 1; i < data.length; i++) {
      if (!data[i][0]) continue;
      rows.push({ classe: data[i][0], pp: data[i][1], del1: data[i][2], del2: data[i][3],
        sup1: data[i][4], sup2: data[i][5], arretS1: data[i][6], conseilS1: data[i][7],
        arretS2: data[i][8], conseilS2: data[i][9],
        heureConseilS1: String(data[i][10]||""), heureConseilS2: String(data[i][11]||"") });
    }
    return createJsonResponse_({ success: true, data: rows });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleSaveClasseInfo_(p, ss) {
  try {
    const ws   = getSheetSafe_(ss, "CLASSES_INFO");
    const data = ws.getDataRange().getValues();
    // Validation : délégués et suppléants doivent être dans ETUDIANTS
    const dEtu = getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues();
    function nomConnu(nom) {
      if (!nom || !nom.trim()) return true;
      const nl = nom.toLowerCase().trim();
      for (let i = 1; i < dEtu.length; i++) {
        const k1 = (String(dEtu[i][2]||"")+" "+String(dEtu[i][3]||"")).toLowerCase().trim();
        const k2 = (String(dEtu[i][3]||"")+" "+String(dEtu[i][2]||"")).toLowerCase().trim();
        if (nl===k1 || nl===k2) return true;
      }
      return false;
    }
    for (const n of [p.del1, p.del2, p.sup1, p.sup2]) {
      if (n && n.trim() && !nomConnu(n))
        return createJsonResponse_({ success: false, message: "Nom non reconnu dans ETUDIANTS : « "+n+" »" });
    }
    const rowVal = [p.classe||"", p.pp||"", p.del1||"", p.del2||"", p.sup1||"", p.sup2||"",
                    p.arretS1||"", p.conseilS1||"", p.arretS2||"", p.conseilS2||"",
                    p.heureConseilS1||"", p.heureConseilS2||""];
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim().toLowerCase() === (p.classe||"").trim().toLowerCase()) {
        ws.getRange(i+1, 1, 1, 12).setValues([rowVal]);
        logAction_(p.emailAuteur||"?", p.vieScRole||"?", "Modification", "Vie scolaire", p.classe, "Infos classe: "+p.classe);
        return createJsonResponse_({ success: true });
      }
    }
    ws.appendRow(rowVal);
    logAction_(p.emailAuteur||"?", p.vieScRole||"?", "Création", "Vie scolaire", p.classe, "Nouvelle classe: "+p.classe);
    return createJsonResponse_({ success: true });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// RAZ des infos classe (PP, délégués, suppléants, dates/heures de conseils) :
// p.toutes === true → toutes les classes ; sinon la seule classe p.classe.
// Le nom de la classe (col A) est conservé ; les anciennes valeurs sont copiées dans ARCHIVES.
function handleRazClasseInfo_(p, ss) {
  try {
    if (['Super-admin', 'Pédagogie', 'Administratif'].indexOf(p.vieScRole) === -1) return createJsonResponse_({ success: false, message: "Accès refusé." });
    const toutes = p.toutes === true;
    const cible = String(p.classe || "").trim().toLowerCase();
    if (!toutes && !cible) return createJsonResponse_({ success: false, message: "Classe non précisée." });
    const ws = getSheetSafe_(ss, "CLASSES_INFO");
    const data = ws.getDataRange().getValues();
    const vides = [["", "", "", "", "", "", "", "", "", "", ""]]; // colonnes B → L
    const archivees = [];
    for (let i = 1; i < data.length; i++) {
      const nom = String(data[i][0] || "").trim();
      if (!nom) continue;
      if (!toutes && nom.toLowerCase() !== cible) continue;
      if (data[i].slice(1, 12).every(v => v === "" || v === null)) continue; // déjà vide
      archivees.push(data[i].slice(0, 12));
      ws.getRange(i + 1, 2, 1, 11).setValues(vides);
    }
    if (!toutes && !archivees.length && !data.some((r, i) => i > 0 && String(r[0] || "").trim().toLowerCase() === cible))
      return createJsonResponse_({ success: false, message: "Classe introuvable." });
    if (archivees.length) {
      _archiveItem_(ss, "Infos classes (RAZ)", p.emailAuteur || "?", toutes ? "RAZ de toutes les classes" : "RAZ de la classe " + p.classe,
        toutes ? "TOUTES" : p.classe, { colonnes: ["Classe","PP","Délégué 1","Délégué 2","Suppléant 1","Suppléant 2","Arrêt S1","Conseil S1","Arrêt S2","Conseil S2","Heure S1","Heure S2"], rows: archivees });
    }
    logAction_(p.emailAuteur || "?", p.vieScRole || "?", "Suppression", "Vie scolaire", toutes ? "TOUTES" : p.classe,
      (toutes ? "RAZ de toutes les classes" : "RAZ de la classe " + p.classe) + " (" + archivees.length + " classe(s) vidée(s), anciennes valeurs dans ARCHIVES)");
    return createJsonResponse_({ success: true, nb: archivees.length });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// VIE SCOLAIRE — PERSONNEL ENCADRANT (onglet Adultes)
// Colonnes : A=ID B=Nom C=Prenom D=Mail_Perso E=Mail_Pro F=Adresse G=CP H=Ville I=Matieres J=Date_entree K=Date_sortie L=Tel M=Etat_formateur
// ==========================================

// Invalide le cache de handleGetPersonnel_ après toute écriture sur Adultes/FORMATEURS.
function _invalidatePersonnelExtCache_() {
  try { CacheService.getScriptCache().remove('personnel_ext_v1'); } catch(e) {}
}

function handleGetPersonnel_(p, ss) {
  // Imputation des affectations faites dans Salles & Simulations : à la demande (bouton) ou une première fois
  // si la colonne dédiée n'existe pas encore ; ensuite à chaque enregistrement d'une simulation.
  var psimErr = "", psimNb = 0;
  if (VIE_SC_ROLES_PERSONNEL.indexOf(p.vieScRole) !== -1) {
    try {
      var wsP = _getFormateursSheet_(ss);
      if (p.actualiser || _psimColonne_(wsP.getRange(1, 1, 1, wsP.getLastColumn()).getValues()[0]) < 0) {
        var lkP = LockService.getScriptLock(); lkP.waitLock(20000);
        try { psimNb = _psimSynchroniser_(ss, p.nomAuteur || p.emailAuteur || "", p.vieScRole); SpreadsheetApp.flush(); } finally { lkP.releaseLock(); }
        if (psimNb) bumpDataVersion_();
      }
    } catch (eP) { psimErr = String(eP); console.error("Imputation simulations : " + eP); }
  }
  if (p.actualiser) return createJsonResponse_(psimErr ? { success: false, message: psimErr } : { success: true, fiches: psimNb });
  // Mise en cache 20s : évite de relire toute la feuille Adultes/FORMATEURS à chaque ouverture.
  return getCachedJsonResponse_('personnel_ext_v1', 20, function() {
  try {
    var ws; try { ws = getSheetSafe_(ss, "Adultes"); } catch(e) { ws = getSheetSafe_(ss, "FORMATEURS"); }
    var data = ws.getDataRange().getValues(); var rows = [], colS = _psimColonne_(data[0]);
    for (var i = 1; i < data.length; i++) {
      if (!data[i][0]) continue;
      var dateE = data[i][9]; var dateS = data[i][10];
      rows.push({
        id:              String(data[i][0]),
        nom:             String(data[i][1]||""),
        prenom:          String(data[i][2]||""),
        mailPerso:       String(data[i][3]||""),
        mailPro:         String(data[i][4]||""),
        adresse:         String(data[i][5]||""),
        cp:              String(data[i][6]||""),
        ville:           String(data[i][7]||""),
        matieres:        String(data[i][8]||""),
        dateEntree:      dateE instanceof Date ? Utilities.formatDate(dateE,Session.getScriptTimeZone(),"dd/MM/yyyy") : String(dateE||""),
        dateSortie:      dateS instanceof Date ? Utilities.formatDate(dateS,Session.getScriptTimeZone(),"dd/MM/yyyy") : String(dateS||""),
        tel:             String(data[i][11]||""),
        etatFormateur:   String(data[i][12]||"NON").trim().toUpperCase(),
        classes:         String(data[i][14]||"").split(",").map(function(c){ return c.trim(); }).filter(Boolean),
        simul:           _psimLire_(colS < 0 ? "" : data[i][colS]),   // ajouts venant de Salles & Simulations
      });
    }
    return createJsonResponse_({ success: true, data: rows });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
  });
}

// Modification du personnel encadrant ouverte à tout le personnel Vie Scolaire
// (Super-admin, Pédagogie, Administratif) — aligné sur WRITE.formateurs côté frontend,
// qui affichait déjà les boutons à ces 3 rôles alors que le backend ne laissait passer
// que Super-admin.
const VIE_SC_ROLES_PERSONNEL = ['Super-admin', 'Pédagogie', 'Administratif'];

function handleSavePersonnel_(p, ss) {
  try {
    if (!VIE_SC_ROLES_PERSONNEL.includes(p.vieScRole)) return createJsonResponse_({ success:false, message:"Accès refusé." });
    var ws; try { ws = getSheetSafe_(ss, "Adultes"); } catch(e) { ws = getSheetSafe_(ss, "FORMATEURS"); }
    var data = ws.getDataRange().getValues();
    var row = [p.id||"", p.nom||"", p.prenom||"", p.mailPerso||"", p.mailPro||"",
               p.adresse||"", p.cp||"", p.ville||"", p.matieres||"",
               p.dateEntree||"", p.dateSortie||"", p.tel||"", (p.etatFormateur||"NON").toUpperCase()];
    // Colonne O : classes où le formateur intervient (mêmes noms de classe que la
    // feuille ETUDIANTS — pas de nomenclature séparée), séparées par virgule.
    var classesStr = (Array.isArray(p.classes) ? p.classes : String(p.classes||"").split(","))
      .map(function(c){ return String(c||"").trim(); }).filter(Boolean).join(",");
    if (p.id) {
      for (var i=1;i<data.length;i++) {
        if (String(data[i][0])===String(p.id)) {
          ws.getRange(i+1,1,1,13).setValues([row]);
          ws.getRange(i+1,15).setValue(classesStr);
          // la fiche garde les classes / matières affectées dans les simulations
          try { SpreadsheetApp.flush(); var lkS = LockService.getScriptLock(); lkS.waitLock(15000); try { _psimSynchroniser_(ss, p.emailAuteur||"?", p.vieScRole); } finally { lkS.releaseLock(); } } catch (eS) { console.error("Imputation simulations : " + eS); }
          logAction_(p.emailAuteur||"?",p.vieScRole||"?","Modification","Vie scolaire",p.id,"Personnel: "+p.nom+" "+p.prenom);
          _invalidatePersonnelExtCache_();
          return createJsonResponse_({ success:true });
        }
      }
    }
    var id = "ADU-"+new Date().getTime().toString().slice(-7);
    row[0]=id;
    ws.appendRow(row);
    // Attribution immédiate d'un code anonyme (questionnaire Qualiopi formateurs)
    var existingCodes = new Set();
    for (var k=1;k<data.length;k++) if (data[k][13]) existingCodes.add(String(data[k][13]));
    ws.getRange(ws.getLastRow(), 14).setValue(_genCodeFormateur_(existingCodes));
    ws.getRange(ws.getLastRow(), 15).setValue(classesStr);
    logAction_(p.emailAuteur||"?",p.vieScRole||"?","Création","Vie scolaire",id,"Personnel: "+p.nom+" "+p.prenom);
    _invalidatePersonnelExtCache_();
    return createJsonResponse_({ success:true, id:id });
  } catch(e) { return createJsonResponse_({ success:false, message:e.toString() }); }
}

function handleDeletePersonnel_(p, ss) {
  try {
    if (!VIE_SC_ROLES_PERSONNEL.includes(p.vieScRole)) return createJsonResponse_({ success:false, message:"Accès refusé." });
    var ws; try { ws = getSheetSafe_(ss, "Adultes"); } catch(e) { ws = getSheetSafe_(ss, "FORMATEURS"); }
    var data = ws.getDataRange().getValues();
    for (var i=1;i<data.length;i++) {
      if (String(data[i][0])===String(p.id)) {
        ws.deleteRow(i+1);
        logAction_(p.emailAuteur||"?",p.vieScRole||"?","Suppression","Vie scolaire",p.id,"Personnel supprimé");
        _invalidatePersonnelExtCache_();
        return createJsonResponse_({ success:true });
      }
    }
    return createJsonResponse_({ success:false, message:"Introuvable." });
  } catch(e) { return createJsonResponse_({ success:false, message:e.toString() }); }
}

// Kept for backward compatibility
function handleGetFormateurs_(p, ss) { return handleGetPersonnel_(p, ss); }
function handleSaveFormateur_(p, ss) { return handleSavePersonnel_(p, ss); }
function handleDeleteFormateur_(p, ss) { return handleDeletePersonnel_(p, ss); }

// ==========================================
// VIE SCOLAIRE — PLANNING
// ==========================================

function handleGetPlanningTaches_(p, ss) {
  try {
    const data = getSheetSafe_(ss, "PLANNING").getDataRange().getValues();
    const isAdmin = p.vieScRole === "Super-admin";
    const userRef   = String(p.userRef||"").trim();
    const userEmail = String(p.emailAuteur||"").toLowerCase();
    // Live priority lookup from REFTACHE
    let refMap = {};
    try {
      const rd = getSheetSafe_(ss, "REFTACHE").getDataRange().getValues();
      for (let j = 1; j < rd.length; j++) {
        if (rd[j][0]) refMap[String(rd[j][0])] = { nom: String(rd[j][1]||""), priorite: Number(rd[j][2]||1) };
      }
    } catch(eR) {}
    const tasks = [];
    for (let i = 1; i < data.length; i++) {
      if (!data[i][0]) continue;
      if (!isAdmin) {
        const tRef   = String(data[i][8]||"").trim();
        const tEmail = String(data[i][4]||"").trim().toLowerCase();
        const match  = (tRef && tRef === userRef) || (!tRef && tEmail === userEmail);
        if (!match) continue;
      }
      const tacheRef = String(data[i][10]||"");
      const refEntry = refMap[tacheRef] || {};
      tasks.push({ id: String(data[i][0]), titre: data[i][1],
        dateDebut: fmtSheetDate_(data[i][2]), dateFin: fmtSheetDate_(data[i][3]),
        referent: data[i][4], statut: data[i][5],
        description: data[i][6], demiJournee: String(data[i][7]||"Matin"),
        referentRef: String(data[i][8]||""), referentNom: String(data[i][9]||""),
        tacheRef: tacheRef, priorite: refEntry.priorite || Number(data[i][11]||1),
        missionId: String(data[i][12]||"")
      });
    }
    return createJsonResponse_({ success: true, data: tasks });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleSavePlanningTache_(p, ss) {
  try {
    const ws = getSheetSafe_(ss, "PLANNING"); const data = ws.getDataRange().getValues();
    const isAdmin = p.vieScRole === "Super-admin";
    const row = [
      p.id||"", p.titre||"", p.dateDebut||"", p.dateFin||"",
      p.referentEmail||p.referent||"", p.statut||"À faire",
      p.description||"", p.demiJournee||"Matin",
      p.referentRef||"", p.referentNom||"",
      p.tacheRef||"", p.priorite||1
    ];
    if (p.id) {
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][0]) !== String(p.id)) continue;
        const existingMissionId = String(data[i][12]||"");
        const rowWithMission = [
          p.id||"", p.titre||"", p.dateDebut||"", p.dateFin||"",
          p.referentEmail||p.referent||"", p.statut||"À faire",
          p.description||"", p.demiJournee||"Matin",
          p.referentRef||"", p.referentNom||"",
          p.tacheRef||"", p.priorite||1, existingMissionId
        ];
        ws.getRange(i+1,1,1,13).setValues([rowWithMission]);
        logAction_(p.emailAuteur||"?", p.vieScRole||"?", "Modification", "Vie scolaire", p.id, "Tâche: "+p.titre);
        // Sync vers mission : si tâche Terminée/Annulée → clôturer la mission liée
        if (existingMissionId && (p.statut === "Terminé" || p.statut === "Annulé")) {
          try {
            var mSyncWs = getSheetSafe_(ss, "MISSIONS"); var mSyncData = mSyncWs.getDataRange().getValues();
            for (var ms = 1; ms < mSyncData.length; ms++) {
              if (String(mSyncData[ms][0]) === existingMissionId) {
                mSyncWs.getRange(ms+1, 9).setValue(p.statut === "Terminé" ? "Clôturé" : "Annulé");
                mSyncWs.getRange(ms+1, 11).setValue(new Date()); break;
              }
            }
          } catch(eS) {}
        }
        if (p.referentEmail && shouldSendEmailToReferent_(p.referentEmail)) {
          try { GmailApp.sendEmail(p.referentEmail, "[HECG] Tâche mise à jour : "+p.titre,
            "Bonjour "+(p.referentNom||"")+",\n\nVotre tâche «"+p.titre+"» a été mise à jour.\n\nStatut : "+p.statut+"\nDate : "+p.dateDebut+" ("+p.demiJournee+")\n\nCordialement,\nL'équipe HECG",
            { name: "CRM HECG" }); } catch(eM) {}
        }
        return createJsonResponse_({ success: true });
      }
    }
    if (!isAdmin) return createJsonResponse_({ success: false, message: "Seul le super-admin peut créer des tâches." });
    const id = "TSK-" + new Date().getTime().toString().slice(-7); row[0] = id;
    ws.appendRow([...row, ""]); // col M (missionId) vide au départ
    logAction_(p.emailAuteur||"?", p.vieScRole||"?", "Création", "Vie scolaire", id, "Tâche: "+p.titre);

    // Créer ou mettre à jour la mission hebdomadaire consolidée pour cette personne
    var missionId = null;
    var emailDest = String(p.referentEmail || p.referent || "").trim().toLowerCase();
    if (emailDest) {
      try {
        var tz     = Session.getScriptTimeZone();
        var mSheet = getSheetSafe_(ss, "MISSIONS");
        var mData  = mSheet.getDataRange().getValues();
        var mNow   = new Date();
        // Calculer le lundi de la semaine de la tâche
        var taskDateObj = new Date((p.dateDebut || Utilities.formatDate(mNow, tz, "yyyy-MM-dd")) + "T12:00:00");
        var dow  = taskDateObj.getDay();
        var diff = dow === 0 ? -6 : 1 - dow;
        var monday = new Date(taskDateObj); monday.setDate(taskDateObj.getDate() + diff);
        var mondayISO = Utilities.formatDate(monday, tz, "yyyy-MM-dd");
        var mondayFr  = Utilities.formatDate(monday, tz, "dd/MM/yyyy");
        var WEEK_TAG  = "[Sem:" + mondayISO + "]";
        var taskLine  = "• " + (p.titre||"?") + " — " + Utilities.formatDate(taskDateObj, tz, "dd/MM") + " (" + (p.demiJournee||"Matin") + ")";
        // Chercher une mission hebdo existante pour cette personne cette semaine
        var existingRow = -1;
        for (var ms = 1; ms < mData.length; ms++) {
          if (String(mData[ms][3]).toLowerCase().trim() === emailDest &&
              String(mData[ms][12]||"").indexOf(WEEK_TAG) !== -1) {
            existingRow = ms; break;
          }
        }
        if (existingRow > 0) {
          // Mission hebdo existante → ajouter la tâche à la description
          var existDesc = String(mData[existingRow][7]||"");
          mSheet.getRange(existingRow + 1, 8).setValue(existDesc ? existDesc + "\n" + taskLine : taskLine);
          missionId = String(mData[existingRow][0]);
        } else {
          // Créer la mission hebdo pour cette semaine
          missionId = "MSW-" + mondayISO.replace(/-/g,"") + "-" + mNow.getTime().toString().slice(-5);
          var mTitle = "📅 Planning — Semaine du " + mondayFr;
          mSheet.appendRow([
            missionId,
            Utilities.formatDate(mNow, tz, "dd/MM/yyyy"),
            Utilities.formatDate(mNow, tz, "HH:mm"),
            emailDest,
            String(p.referentNom || ""),
            "",
            mTitle,
            taskLine,
            "Attribué",
            "",
            mNow,
            Number(p.priorite || 3),
            WEEK_TAG + " " + mTitle,
            String(p.emailAuteur || "")
          ]);
          logAction_(p.emailAuteur||"?", p.vieScRole||"?", "Création", "Missions", missionId,
            "Mission hebdo planning " + mondayFr + " | Pour : " + String(p.referentNom||emailDest));
        }
        // Stocker missionId dans col M de la tâche planning
        ws.getRange(ws.getLastRow(), 13).setValue(missionId);
      } catch(eMission) { Logger.log("Erreur mission planning : " + eMission); }
    }

    if (p.referentEmail && shouldSendEmailToReferent_(p.referentEmail)) {
      try { GmailApp.sendEmail(p.referentEmail, "[HECG] Nouvelle tâche assignée : "+p.titre,
        "Bonjour "+(p.referentNom||"")+",\n\nUne nouvelle tâche vous a été assignée.\n\nTâche : "+p.titre+"\nDate : "+p.dateDebut+" ("+p.demiJournee+")\nStatut : "+(p.statut||"À faire")+"\n\nCordialement,\nL'équipe HECG",
        { name: "CRM HECG" }); } catch(eM) {}
    }
    return createJsonResponse_({ success: true, id: id, missionId: missionId });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleDeletePlanningTache_(p, ss) {
  try {
    if (p.vieScRole !== "Super-admin") return createJsonResponse_({ success: false, message: "Accès refusé." });
    const ws = getSheetSafe_(ss, "PLANNING"); const data = ws.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(p.id)) {
        const titre = String(data[i][1]||"");
        ws.deleteRow(i+1);
        logAction_(p.emailAuteur||"?", p.vieScRole||"?", "Suppression", "Vie scolaire", p.id, "Tâche supprimée: "+titre);
        return createJsonResponse_({ success: true });
      }
    }
    return createJsonResponse_({ success: false, message: "Introuvable." });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// ==========================================
// VIE SCOLAIRE — REFTACHE
// ==========================================

function handleGetRefTaches_(p, ss) {
  try {
    const data = getSheetSafe_(ss, "REFTACHE").getDataRange().getValues(); const list = [];
    for (let i = 1; i < data.length; i++) {
      if (!data[i][0]) continue;
      list.push({ id: String(data[i][0]), nom: String(data[i][1]||""), priorite: Number(data[i][2]||1) });
    }
    return createJsonResponse_({ success: true, data: list });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleSaveRefTache_(p, ss) {
  try {
    if (p.vieScRole !== "Super-admin") return createJsonResponse_({ success: false, message: "Accès refusé." });
    const ws = getSheetSafe_(ss, "REFTACHE"); const data = ws.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(p.id)) {
        ws.getRange(i+1,3).setValue(Number(p.priorite));
        logAction_(p.emailAuteur||"?", p.vieScRole||"?", "Modification", "Vie scolaire", p.id, "Priorité tâche → "+p.priorite);
        return createJsonResponse_({ success: true });
      }
    }
    return createJsonResponse_({ success: false, message: "Tâche introuvable." });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// ══════════════════════════════════════════════════════════════════
// OBJECTIFS HEBDOMADAIRES
// Onglet OBJECTIFS_SEM : A=ID B=SemaineDebut C=Nom D=Quantite E=Priorite F=Descriptif G=EtatMiSemaine H=EtatFinSemaine I=Valide J=CreePar K=DateCre L=RetourEquipes
// ══════════════════════════════════════════════════════════════════

function getOrCreateObjectifsSheet_(ss) {
  var ws = ss.getSheetByName("OBJECTIFS_SEM");
  if (!ws) {
    ws = ss.insertSheet("OBJECTIFS_SEM");
    ws.getRange(1,1,1,13).setValues([["ID","SemaineDebut","Nom","Quantite","Priorite","Descriptif","EtatMiSemaine","EtatFinSemaine","Valide","CreePar","DateCre","RetourEquipes","Pole"]]);
    ws.setFrozenRows(1);
  } else {
    // Migration : ajouter colonne Pole si absente
    var lastCol = ws.getLastColumn();
    var headers = ws.getRange(1, 1, 1, lastCol).getValues()[0];
    if (headers.indexOf("Pole") === -1) ws.getRange(1, lastCol + 1).setValue("Pole");
  }
  return ws;
}

function normValide_(v) {
  return (v === true || String(v).toUpperCase() === 'TRUE') ? 'TRUE' : 'FALSE';
}

function fmtSheetDate_(val) {
  if (!val) return "";
  if (val instanceof Date) return Utilities.formatDate(val, Session.getScriptTimeZone(), "yyyy-MM-dd");
  return String(val);
}

function handleGetObjectifsSemaine_(p, ss) {
  try {
    var ws = getOrCreateObjectifsSheet_(ss);
    var data = ws.getDataRange().getValues();
    var sem = p.semaineDebut || "";
    var dateFin = p.dateFin || "";
    var result = [];
    for (var i = 1; i < data.length; i++) {
      if (!data[i][0]) continue;
      var cellSem = fmtSheetDate_(data[i][1]);
      if (sem) {
        if (dateFin) { if (cellSem < sem || cellSem > dateFin) continue; }
        else { if (cellSem !== sem) continue; }
      }
      result.push({
        id:            String(data[i][0]),
        semaineDebut:  cellSem,
        nom:           String(data[i][2]),
        quantite:      String(data[i][3]),
        priorite:      Number(data[i][4]) || 1,
        descriptif:    String(data[i][5]),
        etatMiSemaine: String(data[i][6]||""),
        etatFinSemaine:String(data[i][7]||""),
        valide:        normValide_(data[i][8]),
        creePar:       String(data[i][9]||""),
        dateCre:       String(data[i][10]||""),
        retourEquipes: String(data[i][11]||""),
        pole:          String(data[i][12]||""),
      });
    }
    return createJsonResponse_({ success: true, data: result });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleSaveObjectifSemaine_(p, ss) {
  try {
    if (p.vieScRole !== "Super-admin") return createJsonResponse_({ success: false, message: "Accès refusé." });
    const ws = getOrCreateObjectifsSheet_(ss);
    const data = ws.getDataRange().getValues();
    if (p.id) {
      // Mise à jour
      for (var i = 1; i < data.length; i++) {
        if (String(data[i][0]) !== String(p.id)) continue;
        ws.getRange(i+1,3,1,7).setValues([[p.nom, p.quantite||"", Number(p.priorite)||1, p.descriptif||"", data[i][6], data[i][7], data[i][8]]]);
        ws.getRange(i+1, 13).setValue(p.pole||"");
        logAction_(p.emailAuteur||"?", p.vieScRole||p.roleAuteur||"?", "Modification", "Vie scolaire", p.id, "Objectif: "+p.nom);
        return createJsonResponse_({ success: true });
      }
      return createJsonResponse_({ success: false, message: "Objectif introuvable." });
    } else {
      // Création — stocker semaineDebut comme texte (apostrophe) pour éviter la conversion en Date
      var id = "OBJ_" + new Date().getTime();
      var newRow = [id, p.semaineDebut||"", p.nom, p.quantite||"", Number(p.priorite)||1, p.descriptif||"", "", "", "FALSE", p.emailAuteur||"?", new Date().toISOString(), "", p.pole||""];
      ws.appendRow(newRow);
      // Forcer colonne B en format texte pour éviter que Sheets convertisse en Date
      var lastRow = ws.getLastRow();
      ws.getRange(lastRow, 2).setNumberFormat("@");
      logAction_(p.emailAuteur||"?", p.vieScRole||p.roleAuteur||"?", "Création", "Vie scolaire", id, "Objectif: "+p.nom);
      return createJsonResponse_({ success: true, id: id });
    }
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleDeleteObjectifSemaine_(p, ss) {
  try {
    if (p.vieScRole !== "Super-admin") return createJsonResponse_({ success: false, message: "Accès refusé." });
    const ws = getOrCreateObjectifsSheet_(ss);
    const data = ws.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(p.id)) {
        const nomObj = String(data[i][2]||"");
        ws.deleteRow(i+1);
        logAction_(p.emailAuteur||"?", p.vieScRole||p.roleAuteur||"?", "Suppression", "Vie scolaire", p.id, "Objectif supprimé: "+nomObj);
        return createJsonResponse_({ success: true });
      }
    }
    return createJsonResponse_({ success: false, message: "Objectif introuvable." });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleUpdateObjectifEtat_(p, ss) {
  try {
    const isSA = p.roleAuteur === 'Super-admin';
    const ws = getOrCreateObjectifsSheet_(ss);
    const data = ws.getDataRange().getValues();

    // Append-only mode for retourEquipes (non-SA users)
    if (p.field === 'appendRetourEquipes') {
      const newEntry = String(p.val || "").trim();
      if (!newEntry) return createJsonResponse_({ success: false, message: "Entrée vide." });
      for (var i = 1; i < data.length; i++) {
        if (String(data[i][0]) === String(p.id)) {
          const existing = String(data[i][11] || "").trim();
          const newVal = existing ? existing + "\n" + newEntry : newEntry;
          ws.getRange(i+1, 12).setValue(newVal);
          logAction_(p.emailAuteur||"?", p.roleAuteur||"?", "Modification", "Vie scolaire", p.id, "Retour équipe objectif: "+String(data[i][2]||""));
          return createJsonResponse_({ success: true });
        }
      }
      return createJsonResponse_({ success: false, message: "Objectif introuvable." });
    }

    // Block non-SA from modifying states and validation
    if (!isSA && (p.field === 'etatMiSemaine' || p.field === 'etatFinSemaine' || p.field === 'valide')) {
      return createJsonResponse_({ success: false, message: "Accès refusé." });
    }

    const colMap = { etatMiSemaine: 7, etatFinSemaine: 8, valide: 9, retourEquipes: 12 };
    const col = colMap[p.field];
    if (!col) return createJsonResponse_({ success: false, message: "Champ inconnu : " + p.field });
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(p.id)) {
        ws.getRange(i+1, col).setValue(p.val);
        logAction_(p.emailAuteur||"?", p.roleAuteur||"?", "Modification", "Vie scolaire", p.id, "Objectif "+p.field+": "+p.val+" — "+String(data[i][2]||""));
        return createJsonResponse_({ success: true });
      }
    }
    return createJsonResponse_({ success: false, message: "Objectif introuvable." });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleGetObjectifsStats_(p, ss) {
  try {
    var ws = getOrCreateObjectifsSheet_(ss);
    var data = ws.getDataRange().getValues();
    var byMonth = {}; // clé = "YYYY-MM"
    for (var i = 1; i < data.length; i++) {
      if (!data[i][0]) continue;
      var sem = fmtSheetDate_(data[i][1]); // "2026-05-18"
      var month = sem.slice(0,7); // "2026-05"
      if (!month) continue;
      if (!byMonth[month]) byMonth[month] = { total:0, ok:0, nok:0, enCours:0, detail:[] };
      var valide = normValide_(data[i][8]);
      var etatFin = String(data[i][7]||"");
      byMonth[month].total++;
      if (valide==="TRUE") byMonth[month].ok++;
      else if (etatFin) byMonth[month].nok++;
      else byMonth[month].enCours++;
      byMonth[month].detail.push({
        id:            String(data[i][0]),
        semaineDebut:  sem,
        nom:           String(data[i][2]),
        quantite:      String(data[i][3]||""),
        priorite:      Number(data[i][4])||1,
        etatMiSemaine: String(data[i][6]||""),
        etatFinSemaine:etatFin,
        valide:        valide,
        retourEquipes: String(data[i][11]||""),
      });
    }
    var months = Object.keys(byMonth).sort();
    var totalAll=0, totalOk=0, totalNok=0, totalEnCours=0;
    months.forEach(function(m){ totalAll+=byMonth[m].total; totalOk+=byMonth[m].ok; totalNok+=byMonth[m].nok; totalEnCours+=byMonth[m].enCours; });
    return createJsonResponse_({ success:true, byMonth:byMonth, months:months, totaux:{total:totalAll,ok:totalOk,nok:totalNok,enCours:totalEnCours} });
  } catch(e) { return createJsonResponse_({ success:false, message:e.toString() }); }
}

function handleGetObjectifsStatsSemaines_(p, ss) {
  try {
    var ws = getOrCreateObjectifsSheet_(ss);
    var data = ws.getDataRange().getValues();
    var bySem = {};
    for (var i = 1; i < data.length; i++) {
      if (!data[i][0]) continue;
      var sem = fmtSheetDate_(data[i][1]);
      if (!sem) continue;
      if (!bySem[sem]) bySem[sem] = { total:0, ok:0, nok:0, enCours:0, detail:[] };
      var valide = normValide_(data[i][8]);
      var etatFin = String(data[i][7]||"");
      bySem[sem].total++;
      if (valide==="TRUE") bySem[sem].ok++;
      else if (etatFin) bySem[sem].nok++;
      else bySem[sem].enCours++;
      bySem[sem].detail.push({
        nom:           String(data[i][2]),
        quantite:      String(data[i][3]||""),
        priorite:      Number(data[i][4])||1,
        etatFinSemaine:etatFin,
        retourEquipes: String(data[i][11]||""),
        valide:        valide,
      });
    }
    var semaines = Object.keys(bySem).sort();
    return createJsonResponse_({ success:true, bySem:bySem, semaines:semaines });
  } catch(e) { return createJsonResponse_({ success:false, message:e.toString() }); }
}

// ══════════════════════════════════════════════════════════════════
// SYNTHÈSE HEBDOMADAIRE
// Onglet SYNTH_SEM : A=SemaineDebut B=PointsForts C=AxesAmelioration D=RapportSemaine E=BulletinSFLIFLA F=DateModif
// ══════════════════════════════════════════════════════════════════

function getOrCreateSynthSheet_(ss) {
  var ws = ss.getSheetByName("SYNTH_SEM");
  if (!ws) {
    ws = ss.insertSheet("SYNTH_SEM");
    ws.getRange(1,1,1,7).setValues([["SemaineDebut","PointsForts","AxesAmelioration","RapportSemaine","BulletinSFLIFLA","DateModif","Commentaires"]]);
    ws.setFrozenRows(1);
  }
  return ws;
}

function handleGetSyntheseSemaine_(p, ss) {
  try {
    var ws = getOrCreateSynthSheet_(ss);
    var data = ws.getDataRange().getValues();
    var sem = p.semaineDebut || "";
    var dateDebut = p.dateDebut || sem;
    var dateFin   = p.dateFin   || sem;
    var result = [];
    for (var i = 1; i < data.length; i++) {
      if (!data[i][0]) continue;
      var cellSem = fmtSheetDate_(data[i][0]);
      if (dateDebut && dateFin) {
        if (cellSem < dateDebut || cellSem > dateFin) continue;
      } else if (sem) {
        if (cellSem !== sem) continue;
      }
      result.push({
        semaineDebut:    cellSem,
        pointsForts:     String(data[i][1]||""),
        axesAmelioration:String(data[i][2]||""),
        rapportSemaine:  String(data[i][3]||""),
        bulletinSFLIFLA: String(data[i][4]||""),
        commentaires:    String(data[i][6]||""),
      });
    }
    return createJsonResponse_({ success:true, data:result });
  } catch(e) { return createJsonResponse_({ success:false, message:e.toString() }); }
}

function handleSaveSyntheseSemaine_(p, ss) {
  try {
    var isSA = p.roleAuteur === 'Super-admin';
    var ws = getOrCreateSynthSheet_(ss);
    var data = ws.getDataRange().getValues();
    var sem = p.semaineDebut || "";
    if (!sem) return createJsonResponse_({ success:false, message:"semaineDebut requis." });

    // Append-only comment (accessible à tous)
    if (p.field === 'appendComment') {
      var newEntry = String(p.val||"").trim();
      if (!newEntry) return createJsonResponse_({ success:false, message:"Commentaire vide." });
      for (var i = 1; i < data.length; i++) {
        if (fmtSheetDate_(data[i][0]) === sem) {
          var existing = String(data[i][6]||"").trim();
          ws.getRange(i+1, 7).setValue(existing ? existing+"\n"+newEntry : newEntry);
          logAction_(p.emailAuteur||"?", p.roleAuteur||"?", "Modification", "Vie scolaire", sem, "Commentaire synthèse semaine");
          return createJsonResponse_({ success:true });
        }
      }
      // Ligne inexistante : créer avec seulement la semaine + commentaire
      ws.appendRow([sem, "", "", "", "", new Date().toISOString(), newEntry]);
      ws.getRange(ws.getLastRow(), 1).setNumberFormat("@");
      logAction_(p.emailAuteur||"?", p.roleAuteur||"?", "Création", "Vie scolaire", sem, "Commentaire synthèse semaine");
      return createJsonResponse_({ success:true });
    }

    // Modification principale — réservée Super-admin
    if (!isSA) return createJsonResponse_({ success:false, message:"Accès refusé." });

    var fieldCol = { pointsForts:2, axesAmelioration:3, rapportSemaine:4, bulletinSFLIFLA:5 };
    for (var i = 1; i < data.length; i++) {
      if (fmtSheetDate_(data[i][0]) === sem) {
        if (p.field) {
          var col = fieldCol[p.field];
          if (!col) return createJsonResponse_({ success:false, message:"Champ inconnu." });
          ws.getRange(i+1, col).setValue(p.val||"");
          ws.getRange(i+1, 6).setValue(new Date().toISOString());
        } else {
          ws.getRange(i+1,2,1,5).setValues([[p.pointsForts||"",p.axesAmelioration||"",p.rapportSemaine||"",p.bulletinSFLIFLA||"",new Date().toISOString()]]);
        }
        logAction_(p.emailAuteur||"?", p.roleAuteur||"?", "Modification", "Vie scolaire", sem, "Synthèse semaine mise à jour");
        return createJsonResponse_({ success:true });
      }
    }
    ws.appendRow([sem, p.pointsForts||"", p.axesAmelioration||"", p.rapportSemaine||"", p.bulletinSFLIFLA||"", new Date().toISOString(), ""]);
    ws.getRange(ws.getLastRow(), 1).setNumberFormat("@");
    logAction_(p.emailAuteur||"?", p.roleAuteur||"?", "Création", "Vie scolaire", sem, "Synthèse semaine créée");
    return createJsonResponse_({ success:true });
  } catch(e) { return createJsonResponse_({ success:false, message:e.toString() }); }
}

function handleGetStatsMatieres_(p, ss) {
  try {
    var dataN = getSheetSafe_(ss, "NOTES_EXAMENS").getDataRange().getValues();
    var diplome = (p.diplome||"").toLowerCase();
    var byMat = {}; // matiere -> { annees: { annee -> {total,>=10,6-9,<6,notes:[]} } }
    for (var i=1;i<dataN.length;i++) {
      var row = dataN[i]; if(!row[0]) continue;
      if(p.diplome && !String(row[3]).toLowerCase().includes(diplome)) continue;
      var mat   = String(row[5]).trim(); if(!mat) continue;
      var annee = String(row[4]).trim();
      var note  = row[6]!==""?parseFloat(row[6]):null;
      if(note===null||isNaN(note)) continue;
      if(!byMat[mat]) byMat[mat]={};
      if(!byMat[mat][annee]) byMat[mat][annee]={total:0,ok:0,recu:0,elim:0,somme:0,notes:[]};
      byMat[mat][annee].total++; byMat[mat][annee].somme+=note; byMat[mat][annee].notes.push(note);
      if(note>=10) byMat[mat][annee].ok++;
      else if(note>=6) byMat[mat][annee].recu++;
      else byMat[mat][annee].elim++;
    }
    // Résumé par matière toutes années
    var result = Object.keys(byMat).sort().map(function(mat){
      var annees = Object.keys(byMat[mat]).sort();
      var total=0,ok=0,recu=0,elim=0,somme=0;
      annees.forEach(function(a){ var d=byMat[mat][a]; total+=d.total; ok+=d.ok; recu+=d.recu; elim+=d.elim; somme+=d.somme; });
      return { mat:mat, total:total, ok:ok, recu:recu, elim:elim,
        moy: total>0?Math.round(somme/total*100)/100:null,
        tauxOk: total>0?Math.round(ok/total*100):0,
        tauxRecu: total>0?Math.round(recu/total*100):0,
        tauxElim: total>0?Math.round(elim/total*100):0,
        parAnnee: annees.map(function(a){ var d=byMat[mat][a];
          return { annee:a, total:d.total, ok:d.ok, recu:d.recu, elim:d.elim,
            moy:d.total>0?Math.round(d.somme/d.total*100)/100:null,
            tauxOk:d.total>0?Math.round(d.ok/d.total*100):0 }; })
      };
    });
    return createJsonResponse_({ success:true, data:result });
  } catch(e) { return createJsonResponse_({ success:false, message:e.toString() }); }
}

function shouldSendEmailToReferent_(email) {
  if (!email || email.indexOf('@') < 0) return false;
  try {
    const store = PropertiesService.getScriptProperties();
    const key   = "PLN_MAIL_" + email.replace(/[^a-zA-Z0-9]/g,"_");
    const last  = store.getProperty(key);
    const now   = new Date().getTime();
    if (!last || (now - parseInt(last)) > 600000) {
      store.setProperty(key, now.toString());
      return true;
    }
    return false;
  } catch(e) { return false; }
}

// ==========================================
// VIE SCOLAIRE — ASPIRATEUR INSCRIPTIONS
// ==========================================

function extractInscriptionFields_(body) {
  var b = body.replace(/&nbsp;/g,' ');
  function ext(field) {
    var rx = new RegExp(field.replace(/[.*+?^${}()|[\]\\]/g,'\\$&')+'[:\\s]*([^<\n\r]+)','i');
    var m = b.match(rx); return m ? m[1].replace(/<[^>]+>/g,'').trim() : '';
  }
  return { nom: ext('Nom'), prenom: ext('Prénom'), email: ext('Email'), tel: ext('N° de Téléphone'),
           formation: ext('Formation souhaitée'), campus: ext('Campus souhaité') };
}

function emailExistsInEtudiants_(ws, email) {
  if (!email) return false;
  var data = ws.getDataRange().getValues();
  var el = email.toLowerCase().trim();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][4]||"").toLowerCase().trim() === el) return true;
  }
  return false;
}

function handlePreviewInscriptions_(p, ss) {
  try {
    if (p.vieScRole !== "Super-admin") return createJsonResponse_({ success: false, message: "Accès refusé." });
    var LABEL = "Inscription_Traitee";
    var label = GmailApp.getUserLabelByName(LABEL);
    if (!label) label = GmailApp.createLabel(LABEL);
    var query = '(from:email@hecg.fr OR subject:"demande de renseignements") subject:inscription -label:'+LABEL;
    var threads = GmailApp.search(query, 0, 50);
    var ws = getSheetSafe_(ss, "ETUDIANTS");
    var previews = [];
    threads.forEach(function(thread) {
      if (thread.getLabels().some(function(l){ return l.getName()===LABEL; })) return;
      thread.getMessages().forEach(function(msg) {
        var f = extractInscriptionFields_(msg.getBody());
        if (!f.nom || !f.prenom) return;
        var doublon = emailExistsInEtudiants_(ws, f.email);
        previews.push({ nom:f.nom, prenom:f.prenom, email:f.email, tel:f.tel,
                        formation:f.formation, campus:f.campus, doublon:doublon,
                        msgId:msg.getId(), threadId:thread.getId() });
      });
    });
    return createJsonResponse_({ success: true, previews: previews });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleAspirerInscriptions_(p, ss) {
  try {
    if (p.vieScRole !== "Super-admin") return createJsonResponse_({ success: false, message: "Accès refusé." });
    var LABEL = "Inscription_Traitee";
    var label = GmailApp.getUserLabelByName(LABEL);
    if (!label) label = GmailApp.createLabel(LABEL);
    var query = '(from:email@hecg.fr OR subject:"demande de renseignements") subject:inscription -label:'+LABEL;
    var threads = GmailApp.search(query, 0, 50);
    var ws = getSheetSafe_(ss, "ETUDIANTS"); var nb = 0; var inseres = [];
    // Filtre par sélection utilisateur (tableau de msgId)
    var selectedMsgIds = p.selectedMsgIds || null;
    threads.forEach(function(thread) {
      if (thread.getLabels().some(function(l){ return l.getName()===LABEL; })) return;
      var hasInsert = false;
      thread.getMessages().forEach(function(msg) {
        var f = extractInscriptionFields_(msg.getBody());
        if (!f.nom || !f.prenom) return;
        f = _sansFormule_(_sansBalises_(f));
        if (emailExistsInEtudiants_(ws, f.email)) return;
        // Si une sélection est fournie, ignorer les messages non sélectionnés
        if (selectedMsgIds && selectedMsgIds.indexOf(msg.getId()) === -1) return;
        var id = "ETU"+new Date().getTime().toString().slice(-5)+Math.floor(Math.random()*100);
        ws.appendRow(_withDateCreation_(ws, [id,"",f.prenom,f.nom,f.email,f.tel,"","","","","","","","Prospect","","Non","Non","","","","PROSPECT",f.formation,f.campus]));
        logAction_("Système","Auto","Création","ETUDIANTS",id,"Inscription web: "+f.prenom+" "+f.nom+" — "+f.formation+" — "+f.campus);
        nb++; inseres.push(f.prenom+" "+f.nom+" ("+f.formation+" / "+f.campus+")");
        hasInsert = true;
      });
      // Archiver le fil seulement si au moins un message a été importé depuis ce fil
      if (hasInsert) {
        thread.addLabel(label);
        thread.moveToArchive();
      }
    });
    return createJsonResponse_({ success: true, nb: nb, inseres: inseres });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// ==========================================
// VIE SCOLAIRE — GED (GOOGLE DRIVE)
// ==========================================

const GED_ROOT_ID = "1zTxBYhZO3E8PeTGEksKKk3IBWk6btriR";

function handleGedListFolder_(p, ss) {
  try {
    const fid    = p.folderId || GED_ROOT_ID;
    const folder = DriveApp.getFolderById(fid);
    const items  = [];
    const subs   = folder.getFolders();
    while (subs.hasNext()) { const f=subs.next(); items.push({ type:"folder", id:f.getId(), name:f.getName(), url:f.getUrl() }); }
    const fils   = folder.getFiles();
    while (fils.hasNext()) {
      const f=fils.next();
      items.push({ type:"file", id:f.getId(), name:f.getName(), url:f.getUrl(),
        mimeType:f.getMimeType(), size:f.getSize(),
        date:Utilities.formatDate(f.getLastUpdated(),Session.getScriptTimeZone(),"dd/MM/yyyy") });
    }
    // Vérification droits GED pour utilisateur non admin
    let droitsOk = true;
    if (p.vieScRole !== "Super-admin") {
      try {
        const wsD = getSheetSafe_(ss, "GED_DROITS"); const dD = wsD.getDataRange().getValues();
        droitsOk = false;
        for (let i=1;i<dD.length;i++) {
          if (String(dD[i][0])!==fid) continue;
          const membres = JSON.parse(String(dD[i][2]||"[]"));
          if (membres.includes(p.emailAuteur) || membres.includes(p.vieScRole)) { droitsOk=true; break; }
        }
        if (!droitsOk && fid === GED_ROOT_ID) droitsOk = true; // Racine toujours accessible
      } catch(e) { droitsOk = true; }
    }
    if (!droitsOk) return createJsonResponse_({ success: false, message: "Accès non autorisé à ce dossier." });
    return createJsonResponse_({ success: true, items: items, folderName: folder.getName(), folderId: fid });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleGedCreateFolder_(p, ss) {
  try {
    if (p.vieScRole !== "Super-admin") return createJsonResponse_({ success: false, message: "Accès refusé." });
    if (!p.name || !p.name.trim()) return createJsonResponse_({ success: false, message: "Nom requis." });
    const parent = DriveApp.getFolderById(p.parentId || GED_ROOT_ID);
    const nf     = parent.createFolder(p.name.trim());
    logAction_(p.emailAuteur||"?","Super-admin","Création","GED",nf.getId(),"Dossier: "+p.name);
    return createJsonResponse_({ success: true, id: nf.getId(), name: nf.getName(), url: nf.getUrl() });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleGedGetDroits_(p, ss) {
  try {
    let wsD; try { wsD = getSheetSafe_(ss,"GED_DROITS"); } catch(e) { return createJsonResponse_({ success:true, membres:[] }); }
    const data = wsD.getDataRange().getValues();
    for (let i=1;i<data.length;i++) {
      if (String(data[i][0])===p.folderId) {
        try { return createJsonResponse_({ success:true, membres:JSON.parse(String(data[i][2]||"[]")) }); }
        catch(e2) { return createJsonResponse_({ success:true, membres:[] }); }
      }
    }
    return createJsonResponse_({ success:true, membres:[] });
  } catch(e) { return createJsonResponse_({ success:false, message:e.toString() }); }
}

function handleGedSetDroits_(p, ss) {
  try {
    if (p.vieScRole !== "Super-admin") return createJsonResponse_({ success:false, message:"Accès refusé." });
    let wsD;
    try { wsD = getSheetSafe_(ss,"GED_DROITS"); }
    catch(e) { wsD=ss.insertSheet("GED_DROITS"); wsD.appendRow(["Drive_Folder_ID","Nom_Dossier","Membres_Autorises"]); wsD.setFrozenRows(1); }
    const data=wsD.getDataRange().getValues(); const val=JSON.stringify(p.membres||[]);
    for (let i=1;i<data.length;i++) { if (String(data[i][0])===p.folderId) { wsD.getRange(i+1,3).setValue(val); return createJsonResponse_({ success:true }); } }
    wsD.appendRow([p.folderId, p.folderName||"", val]);
    return createJsonResponse_({ success:true });
  } catch(e) { return createJsonResponse_({ success:false, message:e.toString() }); }
}

function handleGedUploadFile_(p, ss) {
  try {
    if (!p.folderId||!p.base64Data||!p.fileName||!p.mimeType)
      return createJsonResponse_({ success:false, message:"Paramètres manquants." });
    const folder = DriveApp.getFolderById(p.folderId);
    const blob   = Utilities.newBlob(Utilities.base64Decode(p.base64Data), p.mimeType, p.fileName);
    const file   = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    logAction_(p.emailAuteur||"?", p.vieScRole||"?", "Création","GED",file.getId(),"Fichier: "+p.fileName);
    return createJsonResponse_({ success:true, id:file.getId(), url:file.getUrl(), name:file.getName() });
  } catch(e) { return createJsonResponse_({ success:false, message:e.toString() }); }
}

// ==========================================
// GED — DOSSIERS ÉTUDIANTS
// ==========================================
const GED_ETU_ROOT_ID        = "1VbWpZ-m2puTE1cjdPKaIrqoQScDLGHSb";
const GED_GLOBAL_ROOT_ID     = "1LaCi09POR85Smpz-tBAKMXq9_wb79kBY"; // Racine globale Drive HECG
const GED_CANDIDATURES_ID    = "19HPsxFlHYJeS-EqVunyo8nuHb6ms6vcs"; // Dossier Candidatures
const GED_SCAN_ROOT_ID       = "1oX-eay610TeLfRh8ng25ck2I9pCRp5pS"; // Dossier Étudiants (anciens alternants)

function getOrCreateGedEtuSheet_(ss) {
  var ws;
  try { ws = getSheetSafe_(ss, "GED_ETU"); }
  catch(e) {
    ws = ss.insertSheet("GED_ETU");
    ws.getRange(1,1,1,4).setValues([["ID_Etudiant","NomPrenom","FolderID","FolderUrl"]]);
    ws.setFrozenRows(1); ws.getRange("1:1").setFontWeight("bold");
  }
  return ws;
}

function handleGedGetStudentDocs_(p, ss) {
  try {
    var ws = getOrCreateGedEtuSheet_(ss);
    var data = ws.getDataRange().getValues();
    var folderId = null, folderUrl = null;
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(p.idEtu)) {
        folderId = String(data[i][2]||"").trim();
        folderUrl = String(data[i][3]||"").trim();
        break;
      }
    }
    if (!folderId) return createJsonResponse_({ success: true, linked: false });
    var folder = DriveApp.getFolderById(folderId);
    var files = [], fichesPos = _fpRegistreParFichier_(ss);
    var fils = folder.getFiles();
    while (fils.hasNext()) {
      var f = fils.next();
      files.push(_gedFichierInfo_(f, fichesPos));
    }
    files.sort(function(a,b){ return String(b.tri).localeCompare(String(a.tri)); });
    var subfolders = [];
    var subs = folder.getFolders();
    while (subs.hasNext()) {
      var sf = subs.next();
      subfolders.push({ id: sf.getId(), name: sf.getName(), url: sf.getUrl() });
    }
    return createJsonResponse_({ success: true, linked: true, folderId: folderId, folderUrl: folderUrl, files: files, subfolders: subfolders });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleGedLinkStudentFolder_(p, ss) {
  try {
    if (p.vieScRole !== "Super-admin") return createJsonResponse_({ success: false, message: "Accès refusé." });
    var fid = (p.folderUrl||"").replace(/.*\/folders\//,"").replace(/[?&].*/,"") || p.folderId||"";
    if (!fid) return createJsonResponse_({ success: false, message: "URL ou ID invalide." });
    var folder = DriveApp.getFolderById(fid);
    var url = folder.getUrl();
    var ws = getOrCreateGedEtuSheet_(ss);
    var data = ws.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(p.idEtu)) {
        ws.getRange(i+1,3).setValue(fid); ws.getRange(i+1,4).setValue(url);
        logAction_(p.emailAuteur||p.idAuteur||"?", p.vieScRole||"?", "Liaison dossier GED", "GED_ETU", p.idEtu, (p.emailAuteur||"?") + " a lié le dossier Drive « " + folder.getName() + " » aux documents de " + (p.nomPrenom||p.idEtu||"?"));
        return createJsonResponse_({ success: true, folderId: fid, folderUrl: url });
      }
    }
    ws.appendRow([p.idEtu||"", p.nomPrenom||"", fid, url]);
    logAction_(p.emailAuteur||p.idAuteur||"?", p.vieScRole||"?", "Liaison dossier GED", "GED_ETU", p.idEtu, (p.emailAuteur||"?") + " a lié le dossier Drive « " + folder.getName() + " » aux documents de " + (p.nomPrenom||p.idEtu||"?"));
    return createJsonResponse_({ success: true, folderId: fid, folderUrl: url });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleGedUploadStudentDoc_(p, ss) {
  try {
    if (!p.base64Data || !p.fileName || !p.mimeType) return createJsonResponse_({ success: false, message: "Paramètres manquants." });
    var ws = getOrCreateGedEtuSheet_(ss);
    var data = ws.getDataRange().getValues();
    var folderId = null;
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(p.idEtu)) { folderId = String(data[i][2]||"").trim(); break; }
    }
    if (!folderId) {
      // Pas encore de dossier lié : sous-dossier « GED CRM NOM Prénom » du dossier d'origine s'il existe, sinon dossier dans la GED (pilotage.gs)
      var nomE = "", prenomE = "";
      try { var dEt = getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues(); for (var q = 1; q < dEt.length; q++) if (String(dEt[q][0]).trim() === String(p.idEtu)) { nomE = String(dEt[q][2] || "").trim(); prenomE = String(dEt[q][3] || "").trim(); break; } } catch (eE) {}
      folderId = _gedDossierCrm_(ss, p.idEtu, nomE || p.nomPrenom || p.idEtu, prenomE).getId();
    }
    var folder = DriveApp.getFolderById(folderId);
    var blob = Utilities.newBlob(Utilities.base64Decode(p.base64Data), p.mimeType, p.fileName);
    var file = folder.createFile(blob);
    var nomEtu = p.nomPrenom || p.idEtu || "?";
    var auteurLog = p.emailAuteur || p.idAuteur || "?";
    logAction_(auteurLog, p.vieScRole||p.roleAuteur||"?", "Dépôt document", "GED_ETU", p.idEtu, auteurLog + " a déposé « " + p.fileName + " » dans les documents de " + nomEtu);
    return createJsonResponse_({ success: true, id: file.getId(), url: file.getUrl(), name: file.getName() });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleGedAutoScanStudents_(p, ss) {
  try {
    if (p.vieScRole !== "Super-admin") return createJsonResponse_({ success: false, message: "Accès refusé." });
    var root = DriveApp.getFolderById(GED_ETU_ROOT_ID);
    var items = [];
    var subs = root.getFolders();
    while (subs.hasNext()) { var f=subs.next(); items.push({ name:f.getName(), id:f.getId(), url:f.getUrl() }); }
    // Tentative de lister aussi les fichiers (raccourcis)
    var fils = root.getFiles();
    while (fils.hasNext()) { var ff=fils.next(); if(ff.getMimeType()==='application/vnd.google-apps.shortcut') items.push({ name:ff.getName(), id:ff.getId(), url:ff.getUrl(), isShortcut:true }); }

    var dE = getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues();
    var students = [];
    for (var i = 1; i < dE.length; i++) { if(dE[i][0]) students.push({ id:String(dE[i][0]), nom:String(dE[i][2]||""), prenom:String(dE[i][3]||"") }); }

    var ws = getOrCreateGedEtuSheet_(ss);
    var gedData = ws.getDataRange().getValues();
    var linkedMap = {};
    for (var k = 1; k < gedData.length; k++) if (gedData[k][0]) linkedMap[String(gedData[k][0])] = String(gedData[k][2]||"");

    var matched = 0;
    items.forEach(function(item){
      var nameNorm = item.name.toLowerCase().trim();
      var stu = students.find(function(s){
        var n1=(s.nom+' '+s.prenom).toLowerCase().trim();
        var n2=(s.prenom+' '+s.nom).toLowerCase().trim();
        return n1===nameNorm||n2===nameNorm;
      });
      if (stu && !linkedMap[stu.id]) {
        var existRow = -1;
        for (var gi=1;gi<gedData.length;gi++) if(String(gedData[gi][0])===stu.id){existRow=gi;break;}
        if (existRow>0) { ws.getRange(existRow+1,3).setValue(item.id); ws.getRange(existRow+1,4).setValue(item.url||""); }
        else { ws.appendRow([stu.id, stu.nom+' '+stu.prenom, item.id, item.url||""]); }
        gedData.push([stu.id,'',item.id,'']); // update local cache
        linkedMap[stu.id] = item.id; matched++;
      }
    });
    return createJsonResponse_({ success:true, total:items.length, matched:matched });
  } catch(e) { return createJsonResponse_({ success:false, message:e.toString() }); }
}

/**
 * Recherche les dossiers Drive correspondant à un étudiant dans GED_SCAN_ROOT_ID (tous niveaux, BFS).
 * Retourne les candidats sans lier — la liaison est confirmée manuellement via gedLinkStudentFolder.
 */
function handleGedScanForStudent_(p, ss) {
  try {
    var idEtu  = String(p.idEtu  || "").trim();
    var nom    = String(p.nom    || "").trim();
    var prenom = String(p.prenom || "").trim();

    // Récupère nom/prénom depuis ETUDIANTS si non fournis
    if (idEtu && (!nom || !prenom)) {
      var dE = getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues();
      for (var i = 1; i < dE.length; i++) {
        if (String(dE[i][0]).trim() === idEtu) {
          nom    = String(dE[i][2] || "").trim();
          prenom = String(dE[i][3] || "").trim();
          break;
        }
      }
    }
    if (!nom && !prenom) return createJsonResponse_({ success: false, message: "Nom étudiant introuvable." });

    // Normalisation : minuscules, suppression accents (Unicode range correct), espaces normalisés
    function norm(s) {
      return String(s || "").toLowerCase()
        .normalize("NFD").replace(/[̀-ͯ]/g, "")
        .replace(/[^a-z0-9]/g, " ").replace(/\s+/g, " ").trim();
    }

    // Le drive utilise le format "NOM Prénom" (NOM en caps, Prénom 1ère lettre maj)
    // On compare après normalisation pour être insensible à la casse et aux accents
    var nomNorm    = norm(nom);
    var prenomNorm = norm(prenom);

    function match(folderName) {
      var fn = norm(folderName);
      if (!fn || !nomNorm) return false;

      // Combinaisons exactes "NOM Prénom" / "Prénom NOM"
      var exact1 = nomNorm + (prenomNorm ? " " + prenomNorm : "");
      var exact2 = prenomNorm ? prenomNorm + " " + nomNorm : "";
      if (fn === exact1 || (exact2 && fn === exact2)) return true;
      if (prenomNorm && (fn.startsWith(exact1 + " ") || fn.startsWith(exact2 + " "))) return true;
      if (!prenomNorm && fn === nomNorm) return true;

      // Le dossier contient la combinaison nom+prénom quelque part
      if (fn.indexOf(exact1) !== -1 || (exact2 && fn.indexOf(exact2) !== -1)) return true;

      // Correspondance par tokens : tous les mots significatifs (>1 lettre) du nom ET prénom
      // apparaissent dans le nom du dossier
      var nomTokens    = nomNorm.split(" ").filter(function(t){ return t.length > 1; });
      var prenomTokens = prenomNorm ? prenomNorm.split(" ").filter(function(t){ return t.length > 1; }) : [];
      var allTokens    = nomTokens.concat(prenomTokens);
      if (allTokens.length >= 2) {
        if (allTokens.every(function(t){ return fn.indexOf(t) !== -1; })) return true;
      }
      // Nom seul + prénom partiel (au moins 3 lettres du prénom)
      if (nomTokens.length >= 1 && prenomTokens.length >= 1) {
        var nomOk  = nomTokens.every(function(t){ return fn.indexOf(t) !== -1; });
        var prenomPartial = prenomTokens.some(function(t){ return fn.indexOf(t.slice(0,3)) !== -1; });
        if (nomOk && prenomPartial) return true;
      }
      // Tolérance 1 caractère sur le nom (noms courts peuvent être abrégés)
      if (nomNorm.length >= 5) {
        var nomPrefix4 = nomNorm.slice(0, 4);
        if (fn.indexOf(nomPrefix4) !== -1 && prenomNorm.length >= 2 && fn.indexOf(prenomNorm.slice(0, 2)) !== -1) return true;
      }
      return false;
    }

    var candidates = [];
    var seenIds    = {};
    var inspected  = 0;
    var truncated  = false;

    // BFS sur Candidatures + Dossiers étudiants avec limite de 5 minutes
    // (les dossiers sont emboîtés sur plusieurs niveaux → BFS obligatoire)
    var MAX_TIME_MS = 290000; // 290s ≈ 4min50 — dans la limite des 6min Apps Script
    var startTime   = Date.now();

    seenIds[GED_CANDIDATURES_ID] = true;
    seenIds[GED_SCAN_ROOT_ID]    = true;

    var queue = [];
    try { queue.push({ folder: DriveApp.getFolderById(GED_CANDIDATURES_ID), path: "Candidatures" }); }     catch(e1) {}
    try { queue.push({ folder: DriveApp.getFolderById(GED_SCAN_ROOT_ID),    path: "Dossiers étudiants" }); } catch(e2) {}

    while (queue.length > 0) {
      if (Date.now() - startTime > MAX_TIME_MS) { truncated = true; break; }

      var current = queue.shift();
      inspected++;

      try {
        var children = current.folder.getFolders();
        var toAppend = [];
        while (children.hasNext()) {
          var child     = children.next();
          var childId   = child.getId();
          var childPath = current.path + " / " + child.getName();
          if (match(child.getName())) {
            if (!seenIds[childId]) {
              seenIds[childId] = true;
              candidates.push({ id: childId, name: child.getName(), url: child.getUrl(), path: childPath });
            }
          } else if (!seenIds[childId]) {
            seenIds[childId] = true;
            toAppend.push({ folder: child, path: childPath });
          }
        }
        // DFS à l'intérieur de chaque branche (finit Candidatures avant Dossiers étudiants)
        queue = toAppend.concat(queue);
      } catch(eChild) {}
    }

    return createJsonResponse_({
      success: true, candidates: candidates,
      nom: nom, prenom: prenom,
      inspected: inspected, truncated: truncated,
      scanRoots: ["Candidatures", "Dossiers étudiants"]
    });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// ==========================================
// VIE SCOLAIRE — QUALIOPI
// ==========================================

// handleGetQualiopiPreuves_ : déplacée dans qualiopi.gs
// handleSaveQualiopiPreuve_ : déplacée dans qualiopi.gs
// handleDeleteQualiopiPreuve_ : déplacée dans qualiopi.gs
// ==========================================
// VIE SCOLAIRE — NOTES EN MASSE & RELEVÉ
// ==========================================

function normMatiere_(s) {
  var m = String(s||'').trim().match(/^(UE\s*\d+[a-zA-Z]*)/i);
  return m ? m[1].toLowerCase().replace(/\s+/g,'') : String(s||'').trim().toLowerCase();
}

/**
 * À exécuter UNE SEULE FOIS depuis l'éditeur Apps Script (après avoir, si besoin,
 * ajusté les intitulés dans Referentiel_matieres — ex: seederReferentielMatieres_()).
 *
 * Réécrit, dans NOTES_EXAMENS, l'intitulé de chaque note DCG/DSCG (ex: "UE 1",
 * "UE 1 - Introduction au droit"...) pour qu'il corresponde EXACTEMENT à l'intitulé
 * canonique actuellement défini dans Referentiel_matieres pour ce numéro d'UE
 * (ex: "UE 1 - Fondamentaux du droit"). Le rapprochement UE par UE est déjà robuste
 * aux variantes de titre (normMatiere_/matKey ne regardent que le numéro d'UE), donc
 * ceci n'affecte ni les moyennes ni les mises à jour — c'est un nettoyage cosmétique
 * pour un affichage et des exports homogènes.
 * Ne fusionne pas les doublons éventuels (deux lignes pour la même UE/année) :
 * ceux-ci sont juste signalés dans le Logger pour vérification manuelle.
 */
function harmoniserMatieresNotesExamens_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const wsRef = getSheetSafe_(ss, "Referentiel_matieres");
  const dataRef = wsRef.getDataRange().getValues();
  // Table de correspondance "dcg|ue1" -> "UE 1 - Fondamentaux du droit"
  const canon = {};
  for (let i = 1; i < dataRef.length; i++) {
    const diplome = String(dataRef[i][0]||"").trim().toLowerCase();
    if (diplome !== "dcg" && diplome !== "dscg") continue;
    const label = String(dataRef[i][1]||"").trim();
    const key = diplome + "|" + normMatiere_(label);
    canon[key] = label;
  }

  const ws = getSheetSafe_(ss, "NOTES_EXAMENS");
  const data = ws.getDataRange().getValues();
  const seen = {}; // "idEtu|annee|ue1" -> nb occurrences (détection doublons)
  let nbRenamed = 0;
  const newMatiereCol = data.map(function(row){ return [row[5]]; }); // copie de la colonne F

  for (let i = 1; i < data.length; i++) {
    const row = data[i]; if (!row[0]) continue;
    const classeStr = String(row[3]||"").toLowerCase();
    const isDCG  = /dcg/i.test(classeStr) && !/dscg/i.test(classeStr);
    const isDSCG = /dscg/i.test(classeStr);
    if (!isDCG && !isDSCG) continue;
    const diplome = isDSCG ? "dscg" : "dcg";
    const kue = normMatiere_(row[5]);
    const canonLabel = canon[diplome + "|" + kue];
    if (canonLabel && String(row[5]).trim() !== canonLabel) {
      newMatiereCol[i][0] = canonLabel;
      nbRenamed++;
    }
    const dupKey = String(row[1]) + "|" + String(row[4]).trim() + "|" + kue;
    seen[dupKey] = (seen[dupKey]||0) + 1;
  }

  if (nbRenamed > 0) ws.getRange(1, 6, newMatiereCol.length, 1).setValues(newMatiereCol);

  const doublons = Object.keys(seen).filter(function(k){ return seen[k] > 1; });
  Logger.log(nbRenamed + " intitulé(s) harmonisé(s) dans NOTES_EXAMENS.");
  if (doublons.length) {
    Logger.log(doublons.length + " doublon(s) détecté(s) (même étudiant/année/UE en plusieurs lignes) — à vérifier manuellement :");
    doublons.forEach(function(k){ Logger.log(" - " + k); });
  } else {
    Logger.log("Aucun doublon idEtu/année/UE détecté.");
  }
}

// ==========================================
// AUDIT / NETTOYAGE — Doublons de notes DCG/DSCG entre années
// Cas typique repéré : la même UE saisie deux fois pour le même étudiant, à deux années
// différentes (ex: 2024-2025 puis 2025-2026), avec EXACTEMENT la même note — signe d'un
// ré-import accidentel plutôt que d'un vrai redoublement (où la note change généralement).
// ==========================================

function _detecterDoublonsNotesDCG_(ss) {
  const ws = getSheetSafe_(ss, "NOTES_EXAMENS");
  const data = ws.getDataRange().getValues();
  const groups = {}; // "idEtu|ue1" -> [{rowIndex, id, nomPrenom, annee, note, matiere}, ...]
  for (let i = 1; i < data.length; i++) {
    const row = data[i]; if (!row[0]) continue;
    const classeStr = String(row[3]||"").toLowerCase();
    const isDCG  = /dcg/i.test(classeStr) && !/dscg/i.test(classeStr);
    const isDSCG = /dscg/i.test(classeStr);
    if (!isDCG && !isDSCG) continue;
    const rawNote = String(row[6]||"").trim();
    if (!rawNote || rawNote.toUpperCase() === "NE") continue; // NE non concerné (pas de valeur à comparer)
    const noteNum = parseFloat(rawNote);
    if (isNaN(noteNum)) continue;
    const idEtu = String(row[1]||"").trim();
    const key = idEtu + "|" + normMatiere_(row[5]);
    if (!groups[key]) groups[key] = [];
    groups[key].push({ rowIndex: i, id: String(row[0]), nomPrenom: String(row[2]||""),
      annee: String(row[4]||"").trim(), note: noteNum, matiere: String(row[5]||"") });
  }
  const doublons = []; // { idEtu, nomPrenom, matiere, note, keep, toDelete: [...] }
  Object.keys(groups).forEach(function(key) {
    const entries = groups[key];
    if (entries.length < 2) return;
    const byNote = {};
    entries.forEach(function(e) {
      const nk = e.note.toFixed(2);
      if (!byNote[nk]) byNote[nk] = [];
      byNote[nk].push(e);
    });
    Object.keys(byNote).forEach(function(nk) {
      const sameNote = byNote[nk];
      const distinctAnnees = sameNote.map(function(e){ return e.annee; })
        .filter(function(a, idx, arr){ return arr.indexOf(a) === idx; });
      if (sameNote.length < 2 || distinctAnnees.length < 2) return; // pas un doublon inter-année
      sameNote.sort(function(a,b){ return (a.annee||"").localeCompare(b.annee||""); });
      doublons.push({ idEtu: key.split("|")[0], nomPrenom: sameNote[0].nomPrenom,
        matiere: sameNote[0].matiere, note: sameNote[0].note,
        keep: sameNote[0], toDelete: sameNote.slice(1) });
    });
  });
  return doublons;
}

/**
 * ÉTAPE 1 — À exécuter depuis l'éditeur Apps Script. N'écrit rien, journalise seulement
 * (Affichage > Journaux d'exécution) le détail des doublons trouvés, pour vérification avant
 * suppression via nettoyerDoublonsNotesDCG_().
 */
function auditDoublonsNotesDCG_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const doublons = _detecterDoublonsNotesDCG_(ss);
  if (!doublons.length) { Logger.log("Aucun doublon détecté."); return; }
  Logger.log(doublons.length + " doublon(s) détecté(s) — même UE, même note, années différentes :");
  doublons.forEach(function(d) {
    Logger.log(" - " + d.nomPrenom + " (" + d.idEtu + ") — " + d.matiere + " = " + d.note.toFixed(2) +
      " | À CONSERVER : " + d.keep.annee + " (ligne " + (d.keep.rowIndex + 1) + ")" +
      " | À SUPPRIMER : " + d.toDelete.map(function(x){ return x.annee + " (ligne " + (x.rowIndex + 1) + ")"; }).join(", "));
  });
}

/**
 * ÉTAPE 2 — À exécuter APRÈS avoir vérifié le résultat de auditDoublonsNotesDCG_(). Supprime les
 * doublons identifiés en ne conservant que la ligne de l'année la plus ancienne pour chaque
 * couple (étudiant, UE, note).
 */
function nettoyerDoublonsNotesDCG_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const doublons = _detecterDoublonsNotesDCG_(ss);
  if (!doublons.length) { Logger.log("Aucun doublon détecté — rien à supprimer."); return; }
  const ws = getSheetSafe_(ss, "NOTES_EXAMENS");
  const rowsToDelete = [];
  doublons.forEach(function(d) { d.toDelete.forEach(function(x){ rowsToDelete.push(x.rowIndex + 1); }); });
  const uniqueRows = rowsToDelete.filter(function(r, idx, arr){ return arr.indexOf(r) === idx; })
    .sort(function(a,b){ return b - a; }); // décroissant : supprimer du bas vers le haut sans décaler les lignes restantes
  uniqueRows.forEach(function(r) { ws.deleteRow(r); });
  Logger.log(uniqueRows.length + " ligne(s) supprimée(s) (" + doublons.length + " doublon(s) nettoyé(s), plus ancienne année conservée à chaque fois).");
}

function handleSaveNotesBulk_(p, ss) {
  try {
    if (!['Super-admin','Pédagogie','Administratif'].includes(p.vieScRole))
      return createJsonResponse_({ success: false, message: "Accès refusé." });
    const ws   = getSheetSafe_(ss, "NOTES_EXAMENS");
    const data = ws.getDataRange().getValues();
    const notes = p.notes || [];
    const toDeleteIds = p.toDelete || [];
    let nbInsert = 0, nbUpdate = 0, nbDelete = 0;

    // 1. Mises à jour et créations
    for (const n of notes) {
      if (n.note === "" || n.note === null || n.note === undefined) continue;
      const rawN = String(n.note).trim();
      const isNE = rawN.toUpperCase() === "NE";
      const note   = isNE ? "NE" : parseFloat(rawN);
      const coeff  = parseFloat(n.coeff) || 0;
      const points = isNE ? 0 : Math.round(parseFloat(note) * coeff * 100) / 100;
      let found = false;
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][1]) !== String(p.idEtu)) continue;
        if (String(data[i][4]).trim() !== String(p.annee).trim()) continue;
        if (normMatiere_(data[i][5]) !== normMatiere_(n.matiere)) continue;
        ws.getRange(i+1,7).setValue(note);
        ws.getRange(i+1,8).setValue(coeff);
        ws.getRange(i+1,9).setValue(isNE ? 0 : points);
        // La classe saisie/corrigée dans le formulaire (p.classe) fait toujours foi — permet de
        // rectifier une classe erronée juste avant l'enregistrement, même sur des lignes déjà saisies.
        if (p.classe || p.diplome) ws.getRange(i+1,4).setValue(p.classe||p.diplome||"");
        if (n.sujetMemoire)    ws.getRange(i+1,11).setValue(n.sujetMemoire);
        if (n.referentMemoire) ws.getRange(i+1,12).setValue(n.referentMemoire);
        data[i][6]=note; data[i][7]=coeff; data[i][8]=points;
        found = true; nbUpdate++;
        break;
      }
      if (!found) {
        const id = "NOT-" + new Date().getTime() + "-" + Math.floor(Math.random()*999);
        ws.appendRow([id, p.idEtu||"", p.nomPrenom||"", p.classe||p.diplome||"", p.annee||"",
          n.matiere||"", note, coeff, points, "", n.sujetMemoire||"", n.referentMemoire||""]);
        nbInsert++;
      }
    }

    // 2. Suppressions (notes vidées manuellement) — relire les données après les updates
    if (toDeleteIds.length > 0) {
      const freshData = ws.getDataRange().getValues();
      const rowsToDelete = [];
      for (let i = 1; i < freshData.length; i++) {
        if (toDeleteIds.includes(String(freshData[i][0]))) rowsToDelete.push(i + 1);
      }
      rowsToDelete.sort((a, b) => b - a).forEach(r => { ws.deleteRow(r); nbDelete++; });
    }

    logAction_(p.emailAuteur||"?", p.vieScRole||"?", "Modification", "Vie scolaire", p.idEtu,
      "Saisie notes: "+p.nomPrenom+" — "+p.annee+" — "+nbInsert+" créées, "+nbUpdate+" maj, "+nbDelete+" supp.");
    return createJsonResponse_({ success: true, nbInsert, nbUpdate, nbDelete });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// Correction "après la saisie" : rectifie la classe déjà enregistrée sur les notes existantes
// d'un étudiant pour une année précise (sans toucher aux autres années — un même étudiant DCG
// peut légitimement avoir une classe différente d'une année sur l'autre : DCG1 puis DCG2...).
function handleUpdateNotesClasse_(p, ss) {
  try {
    if (!['Super-admin','Pédagogie','Administratif'].includes(p.vieScRole))
      return createJsonResponse_({ success: false, message: "Accès refusé." });
    if (!p.idEtu || !p.annee || !p.classe)
      return createJsonResponse_({ success: false, message: "Paramètres manquants." });
    const ws = getSheetSafe_(ss, "NOTES_EXAMENS");
    const data = ws.getDataRange().getValues();
    let nb = 0;
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][1]).trim() !== String(p.idEtu).trim()) continue;
      if (String(data[i][4]).trim() !== String(p.annee).trim()) continue;
      ws.getRange(i+1, 4).setValue(p.classe);
      nb++;
    }
    logAction_(p.emailAuteur||"?", p.vieScRole||"?", "Modification", "Vie scolaire", p.idEtu,
      "Correction classe (" + p.annee + ") → " + p.classe + " — " + nb + " ligne(s)");
    return createJsonResponse_({ success: true, nb: nb });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// ==========================================
// STATISTIQUES PROMOTION — EXCLUSIONS MANUELLES (cas par cas, avec commentaire)
// Permet d'écarter ponctuellement un étudiant du taux de réussite/échec (litige, dossier en
// cours de régularisation...) sans toucher à ses notes ni à son résultat.
// ==========================================

function _getStatsExclusionsSheet_(ss) {
  var ws;
  try { ws = getSheetSafe_(ss, "NOTES_STATS_EXCLUSIONS"); }
  catch (e) {
    ws = ss.insertSheet("NOTES_STATS_EXCLUSIONS");
    ws.appendRow(["idEtu","diplome","annee","exclu","commentaire","dateModif","auteur"]);
    ws.setFrozenRows(1);
  }
  return ws;
}

function handleGetStatsExclusions_(p, ss) {
  try {
    const ws = _getStatsExclusionsSheet_(ss);
    const data = ws.getDataRange().getValues();
    const list = [];
    for (let i = 1; i < data.length; i++) {
      if (!data[i][0]) continue;
      list.push({ idEtu: String(data[i][0]), diplome: String(data[i][1]||""), annee: String(data[i][2]||""),
        exclu: String(data[i][3]||"").toUpperCase()==="OUI", commentaire: String(data[i][4]||"") });
    }
    return createJsonResponse_({ success: true, data: list });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleSaveStatsExclusion_(p, ss) {
  try {
    if (!['Super-admin','Pédagogie','Administratif'].includes(p.vieScRole))
      return createJsonResponse_({ success: false, message: "Accès refusé." });
    if (!p.idEtu || !p.diplome || !p.annee)
      return createJsonResponse_({ success: false, message: "Paramètres manquants." });
    const ws = _getStatsExclusionsSheet_(ss);
    const data = ws.getDataRange().getValues();
    const dateStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm");
    const exclu = p.exclu ? "OUI" : "NON";
    const commentaire = p.commentaire || "";
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim()===String(p.idEtu).trim() && String(data[i][1])===String(p.diplome) && String(data[i][2])===String(p.annee)) {
        // Ligne devenue inutile (non exclu + pas de commentaire) : on la supprime pour garder la feuille propre
        if (exclu==="NON" && !commentaire.trim()) { ws.deleteRow(i+1); return createJsonResponse_({ success:true }); }
        ws.getRange(i+1,4,1,4).setValues([[exclu, commentaire, dateStr, p.emailAuteur||"?"]]);
        return createJsonResponse_({ success: true });
      }
    }
    if (exclu==="NON" && !commentaire.trim()) return createJsonResponse_({ success: true }); // rien à créer
    ws.appendRow([p.idEtu, p.diplome, p.annee, exclu, commentaire, dateStr, p.emailAuteur||"?"]);
    logAction_(p.emailAuteur||"?", p.vieScRole||"?", "Modification", "Vie scolaire", p.idEtu,
      "Exclusion stats (" + p.diplome + " " + p.annee + ") : " + exclu + (commentaire?" — "+commentaire:""));
    return createJsonResponse_({ success: true });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

const RELEVE_ROOT_ID = "1UGf647KDLmzbn8uZPn8xLnzxmchFAgl-";

function handleUploadReleveNote_(p, ss) {
  try {
    if (!['Super-admin','Pédagogie','Administratif'].includes(p.vieScRole))
      return createJsonResponse_({ success: false, message: "Accès refusé." });
    if (!p.base64Data || !p.fileName || !p.mimeType)
      return createJsonResponse_({ success: false, message: "Paramètres manquants." });
    // Trouver/créer le sous-dossier [Diplôme]
    const root    = DriveApp.getFolderById(RELEVE_ROOT_ID);
    const diplome = (p.diplome || "Autres").replace(/[\\/:*?"<>|]/g, '_');
    const annee   = (p.annee   || "").replace(/[\\/:*?"<>|]/g, '_');
    function getOrCreate(parent, name) {
      const it = parent.getFoldersByName(name);
      return it.hasNext() ? it.next() : parent.createFolder(name);
    }
    const dipFolder  = getOrCreate(root, diplome);
    const annFolder  = getOrCreate(dipFolder, annee);
    // Renommer le fichier : ANNEE_NOM_PRENOM_DIPLOME_CLASSE.ext
    const ext        = p.fileName.includes('.') ? p.fileName.split('.').pop() : '';
    const nomClean   = (p.nom||p.nomPrenom||"").replace(/[\\/:*?"<>|]/g,'_').replace(/\s+/g,'_');
    const prenomClean= (p.prenom||"").replace(/[\\/:*?"<>|]/g,'_').replace(/\s+/g,'_');
    const dipClean   = (p.diplome||"").replace(/[\\/:*?"<>|\\s]/g,'_');
    const classClean = (p.classe||"").replace(/[\\/:*?"<>|]/g,'_').replace(/\s+/g,'_');
    const nameParts  = [annee, nomClean, prenomClean, dipClean, classClean].filter(Boolean);
    const newName    = (nameParts.join("_") + (ext ? '.'+ext : '')).replace(/__+/g,'_');
    const blob  = Utilities.newBlob(Utilities.base64Decode(p.base64Data), p.mimeType, newName);
    const file  = annFolder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    logAction_(p.emailAuteur||"?", p.vieScRole||"?", "Création","Vie scolaire",file.getId(),"Relevé de notes: "+newName);
    // Persistance du relevé en base (feuille RELEVES_NOTES)
    try {
      let wsR; try { wsR = getSheetSafe_(ss, "RELEVES_NOTES"); } catch(e2) { wsR = ss.insertSheet("RELEVES_NOTES"); wsR.appendRow(["id","idEtu","nomPrenom","annee","diplome","classe","fileName","fileUrl","fileId","dateUpload"]); }
      const dateStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm");
      const rid = "REL-" + new Date().getTime();
      wsR.appendRow([rid, p.idEtu||"", p.nomPrenom||"", p.annee||"", p.diplome||"", p.classe||"", newName, file.getUrl(), file.getId(), dateStr]);
    } catch(e2) { Logger.log("RELEVES_NOTES non maj : " + e2); }
    return createJsonResponse_({ success: true, id: file.getId(), url: file.getUrl(), name: newName });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleGetReleveNotes_(p, ss) {
  try {
    let ws; try { ws = getSheetSafe_(ss, "RELEVES_NOTES"); } catch(e) { return createJsonResponse_({ success: true, data: [] }); }
    const data = ws.getDataRange().getValues();
    const list = [];
    for (let i = 1; i < data.length; i++) {
      if (!data[i][0]) continue;
      if (p.idEtu && String(data[i][1]).trim() !== String(p.idEtu).trim()) continue;
      if (p.diplome) {
        const rc = String(data[i][4]).toUpperCase();
        const dc = p.diplome.toUpperCase();
        if (!rc.includes(dc) && !(dc.startsWith('BTS') && rc.startsWith('BTS'))) continue;
      }
      list.push({ id: String(data[i][0]), idEtu: String(data[i][1]), nomPrenom: String(data[i][2]),
        annee: String(data[i][3]), diplome: String(data[i][4]), classe: String(data[i][5]),
        fileName: String(data[i][6]), fileUrl: String(data[i][7]), fileId: String(data[i][8]),
        dateUpload: String(data[i][9]) });
    }
    return createJsonResponse_({ success: true, data: list });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleDeleteReleveNote_(p, ss) {
  try {
    if (!['Super-admin','Pédagogie','Administratif'].includes(p.vieScRole))
      return createJsonResponse_({ success: false, message: "Accès refusé." });
    if (!p.id) return createJsonResponse_({ success: false, message: "Identifiant manquant." });
    const ws = getSheetSafe_(ss, "RELEVES_NOTES");
    const data = ws.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) !== String(p.id)) continue;
      const fileId = String(data[i][8]||"");
      const fileName = String(data[i][6]||"");
      if (fileId) { try { DriveApp.getFileById(fileId).setTrashed(true); } catch(eDrive) {} }
      ws.deleteRow(i+1);
      logAction_(p.emailAuteur||"?", p.vieScRole||"?", "Suppression", "Vie scolaire", p.id, "Relevé supprimé : " + fileName);
      return createJsonResponse_({ success: true });
    }
    return createJsonResponse_({ success: false, message: "Relevé introuvable." });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// ==========================================
// VIE SCOLAIRE — PERSONNEL LIST (GED DROITS)
// ==========================================

function handleGetPersonnelList_(p, ss) {
  try {
    const data = getPersonnelDataCached_(ss);
    const list = [];
    for (let i = 1; i < data.length; i++) {
      if (!data[i][0]) continue;
      if (!p.inclureRevoques && _persoRevoque_(data, i)) continue;   // comptes révoqués : hors des listes
      const email = String(data[i][6]||"").trim().toLowerCase();
      const nom   = String(data[i][2]||"")+" "+String(data[i][1]||"");
      list.push({ ref: String(data[i][0]), nom: nom.trim(), email: email, role: String(data[i][5]||"") });
    }
    return createJsonResponse_({ success: true, data: list });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// ==========================================
// VIE SCOLAIRE — QUALIOPI UPLOAD FICHIER
// ==========================================

const QUALIOPI_ROOT_ID = "1Byn9V9FX1N0enndO1CnI8DnIlnu-YoKl";

// handleUploadQualiopiFile_ : déplacée dans qualiopi.gs
// handleGetQualiopiDossierUrl_ : déplacée dans qualiopi.gs
// ==========================================
// VIE SCOLAIRE — QUALIOPI : ENQUÊTE FORMATEURS (Indicateurs 14 & 17)
// Chaque formateur en poste dispose d'un code anonyme fixe (colonne 14 de
// l'onglet Adultes/FORMATEURS). Le lien envoyé manuellement par mail ne
// contient que ce code : le formateur ne voit jamais son nom sur le
// formulaire, mais le code permet en interne de savoir qui a répondu
// (relance) tout en gardant les réponses détaillées non-nominatives dans
// les statistiques agrégées.
// ==========================================

function _getFormateursSheet_(ss) {
  try { return getSheetSafe_(ss, "Adultes"); } catch(e) { return getSheetSafe_(ss, "FORMATEURS"); }
}

function _genCodeFormateur_(existingCodes) {
  const chars = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789"; // sans caractères ambigus (0/O, 1/I)
  let code;
  do {
    code = "FMT-";
    for (let i = 0; i < 5; i++) code += chars.charAt(Math.floor(Math.random() * chars.length));
  } while (existingCodes.has(code));
  existingCodes.add(code);
  return code;
}

function _findFormateurByCode_(ss, code) {
  if (!code) return null;
  const ws = _getFormateursSheet_(ss);
  const data = ws.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][13] || "").trim() === String(code).trim()) {
      return { id: String(data[i][0]), nom: String(data[i][1]||""), prenom: String(data[i][2]||"") };
    }
  }
  return null;
}

/**
 * À exécuter UNE SEULE FOIS depuis l'éditeur Apps Script.
 * Attribue un code anonyme fixe à chaque formateur qui n'en a pas encore.
 * (Les codes se génèrent aussi automatiquement à la volée sur les nouveaux
 * formateurs et lors de la génération des liens d'envoi.)
 */
function seedCodesAnonymesFormateurs_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ws = _getFormateursSheet_(ss);
  const data = ws.getDataRange().getValues();
  const existing = new Set();
  for (let i = 1; i < data.length; i++) if (data[i][13]) existing.add(String(data[i][13]));
  let nb = 0;
  for (let j = 1; j < data.length; j++) {
    if (!data[j][0] || data[j][13]) continue;
    ws.getRange(j + 1, 14).setValue(_genCodeFormateur_(existing));
    nb++;
  }
  Logger.log(nb + " code(s) anonyme(s) attribué(s).");
}

/**
 * Point d'entrée public appelé directement depuis questionnaire_qualiopi.html
 * via google.script.run (page HtmlService servie par doGet — pas d'appel
 * HTTP, donc pas de session à valider).
 */
function submitQuestionnaireQualiopi(json) {
  try {
    const p  = _sansBalises_(JSON.parse(json));
    if (String(json).length > 40000) throw new Error("Réponse trop longue.");
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const formateur = _findFormateurByCode_(ss, p.code);
    if (!formateur) throw new Error("Lien invalide ou expiré.");
    let ws;
    try { ws = getSheetSafe_(ss, "QUESTIONNAIRES_QUALIOPI"); }
    catch (e) {
      ws = ss.insertSheet("QUESTIONNAIRES_QUALIOPI");
      ws.appendRow(["id","code","dateReponse","reponsesJson"]);
      ws.hideSheet();
    }
    const id = "QST-" + new Date().getTime();
    const dateStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm");
    ws.appendRow([id, String(p.code), dateStr, JSON.stringify(p.reponses || {})]);
    return "SUCCESS";
  } catch (e) {
    throw new Error("Erreur lors de l'enregistrement : " + e.toString());
  }
}

// Traitement statistique automatique : moyenne par question (clés numériques,
// ex. q14_1) et regroupement des commentaires libres (clés textuelles).
function handleGetQuestionnaireQualiopiStats_(p, ss) {
  try {
    if (!['Super-admin','Pédagogie'].includes(p.vieScRole)) return createJsonResponse_({ success:false, message:"Accès refusé." });
    let ws; try { ws = getSheetSafe_(ss, "QUESTIONNAIRES_QUALIOPI"); }
    catch(e) { return createJsonResponse_({ success:true, data:{ nbReponses:0, stats:{}, comments:{} } }); }
    const data = ws.getDataRange().getValues();
    const stats = {}, comments = {};
    let nbReponses = 0;
    for (let i = 1; i < data.length; i++) {
      if (!data[i][0]) continue;
      nbReponses++;
      let reps; try { reps = JSON.parse(data[i][3] || "{}"); } catch(eJ) { reps = {}; }
      Object.keys(reps).forEach(function(k) {
        const v = reps[k], num = parseFloat(v);
        if (v !== "" && v !== null && v !== undefined && !isNaN(num) && String(v).trim() === String(num)) {
          if (!stats[k]) stats[k] = { sum:0, n:0 };
          stats[k].sum += num; stats[k].n++;
        } else if (v) {
          if (!comments[k]) comments[k] = [];
          comments[k].push(String(v));
        }
      });
    }
    const avgStats = {};
    Object.keys(stats).forEach(function(k) { avgStats[k] = { avg: Math.round((stats[k].sum/stats[k].n)*100)/100, n: stats[k].n }; });
    return createJsonResponse_({ success:true, data:{ nbReponses: nbReponses, stats: avgStats, comments: comments } });
  } catch(e) { return createJsonResponse_({ success:false, message:e.toString() }); }
}

// Suivi nominatif (interne) : qui a répondu, pour relance des formateurs silencieux.
function handleGetQuestionnaireQualiopiSuivi_(p, ss) {
  try {
    if (!['Super-admin','Pédagogie'].includes(p.vieScRole)) return createJsonResponse_({ success:false, message:"Accès refusé." });
    const wsP = _getFormateursSheet_(ss);
    const dataP = wsP.getDataRange().getValues();
    const repondants = {};
    try {
      const wsQ = getSheetSafe_(ss, "QUESTIONNAIRES_QUALIOPI");
      const dataQ = wsQ.getDataRange().getValues();
      for (let i = 1; i < dataQ.length; i++) { if (dataQ[i][0]) repondants[String(dataQ[i][1])] = String(dataQ[i][2]); }
    } catch(e2) {}
    const list = [];
    for (let j = 1; j < dataP.length; j++) {
      if (!dataP[j][0]) continue;
      if (String(dataP[j][12]||"").trim().toUpperCase() !== "OUI") continue; // formateurs actifs uniquement
      if (String(dataP[j][10]||"").trim() !== "") continue; // exclure les sortis
      const code = String(dataP[j][13]||"");
      if (!code) continue;
      list.push({
        nom: String(dataP[j][1]||""), prenom: String(dataP[j][2]||""),
        email: String(dataP[j][4]||dataP[j][3]||""), code: code,
        aRepondu: !!repondants[code], dateReponse: repondants[code]||""
      });
    }
    return createJsonResponse_({ success:true, data:list });
  } catch(e) { return createJsonResponse_({ success:false, message:e.toString() }); }
}

// Génère (et attribue si besoin) les liens individuels à copier dans le mail manuel.
function handleGetQuestionnaireLinks_(p, ss) {
  try {
    if (!['Super-admin','Pédagogie'].includes(p.vieScRole)) return createJsonResponse_({ success:false, message:"Accès refusé." });
    const wsP = _getFormateursSheet_(ss);
    const dataP = wsP.getDataRange().getValues();
    const existing = new Set();
    for (let k = 1; k < dataP.length; k++) if (dataP[k][13]) existing.add(String(dataP[k][13]));
    const baseUrl = ScriptApp.getService().getUrl();
    const list = [];
    for (let j = 1; j < dataP.length; j++) {
      if (!dataP[j][0]) continue;
      if (String(dataP[j][12]||"").trim().toUpperCase() !== "OUI") continue;
      if (String(dataP[j][10]||"").trim() !== "") continue;
      let code = String(dataP[j][13]||"");
      if (!code) { code = _genCodeFormateur_(existing); wsP.getRange(j+1, 14).setValue(code); }
      list.push({
        nom: String(dataP[j][1]||""), prenom: String(dataP[j][2]||""),
        email: String(dataP[j][4]||dataP[j][3]||""),
        lien: baseUrl + "?page=questionnaire&code=" + code
      });
    }
    return createJsonResponse_({ success:true, data:list });
  } catch(e) { return createJsonResponse_({ success:false, message:e.toString() }); }
}

// ==========================================
// SEEDER ONE-SHOT — RÉFÉRENTIEL MATIÈRES
// ==========================================
/**
 * À exécuter UNE SEULE FOIS depuis l'éditeur Apps Script.
 * Initialise Referentiel_matieres avec BTS CG, DCG et DSCG.
 */
function seederReferentielMatieres_() {
  const ss = SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ");
  let ws;
  try { ws = getSheetSafe_(ss, "Referentiel_matieres"); }
  catch(e) {
    ws = ss.insertSheet("Referentiel_matieres");
    ws.appendRow(["Diplome","Matiere","Type","Coefficient"]);
    ws.setFrozenRows(1); ws.getRange("1:1").setFontWeight("bold");
  }
  ws.getRange(1,3).setValue("Type"); // Assure l'en-tête col C
  const lastRow = ws.getLastRow();
  if (lastRow > 1) ws.deleteRows(2, lastRow - 1);
  const rows = [
    // BTS CG — coeff officiels (arrêté BTS CG)
    ["BTS CG","CEJM",      "generale",   3],
    ["BTS CG","Math",       "generale",   2],
    ["BTS CG","CGE",        "generale",   5],
    ["BTS CG","Anglais",    "generale",   2],
    ["BTS CG","E5",         "pro",        4],
    ["BTS CG","E6",         "pro",        3],
    ["BTS CG","E7",         "pro",        3],
    ["BTS CG","E8",         "pro",        4],
    ["BTS CG","EF1",        "facultative",2],
    ["BTS CG","EF2",        "facultative",2],
    ["BTS CG","EF3",        "facultative",2],
    ["BTS CG","Autre",      "autre",      1],
    // DCG — 14 UE, coeff = 1 pour toutes, UE14 facultative
    ["DCG","UE 1 - Fondamentaux du droit",                      "principale",1],
    ["DCG","UE 2 - Droit des sociétés et des groupements",      "principale",1],
    ["DCG","UE 3 - Droit social",                               "principale",1],
    ["DCG","UE 4 - Droit fiscal",                               "principale",1],
    ["DCG","UE 5 - Économie contemporaine",                     "principale",1],
    ["DCG","UE 6 - Finance d'entreprise",                       "principale",1],
    ["DCG","UE 7 - Management et organisation",                 "principale",1],
    ["DCG","UE 8 - Systèmes d'information de gestion",          "principale",1],
    ["DCG","UE 9 - Introduction à la comptabilité",             "principale",1],
    ["DCG","UE 10 - Comptabilité approfondie",                  "principale",1],
    ["DCG","UE 11 - Contrôle de gestion",                       "principale",1],
    ["DCG","UE 12 - Anglais des affaires",                      "principale",1],
    ["DCG","UE 13 - Relations professionnelles",                "principale",1],
    ["DCG","UE 14 - LV2",                                       "facultative",1],
    // DSCG — 7 UE obligatoires (UE 6 Anglais, UE 7 Mémoire) + UE 8 LV2 facultative
    ["DSCG","UE 1 - Gestion juridique, fiscale et sociale",     "principale",1.5],
    ["DSCG","UE 2 - Finance",                                   "principale",1],
    ["DSCG","UE 3 - Management et contrôle de gestion",         "principale",1],
    ["DSCG","UE 4 - Comptabilité et audit",                     "principale",1.5],
    ["DSCG","UE 5 - Management des systèmes d'information",     "principale",1],
    ["DSCG","UE 6 - Anglais des affaires",                      "principale",1],
    ["DSCG","UE 7 - Mémoire",                                   "principale",1],
    ["DSCG","UE 8 - LV2",                                       "facultative",1],
  ];
  ws.getRange(2, 1, rows.length, 4).setValues(rows);
  console.log("✅ seederReferentielMatieres_ : " + rows.length + " matières initialisées.");
}

// ==========================================
// PLANNING — MIGRATION TACHES → MISSIONS (semaine 25-30 mai 2026)
// ==========================================

function handleMigratePlanningWeek_(p, ss) {
  try {
    if (p.vieScRole !== "Super-admin") return createJsonResponse_({ success: false, message: "Accès refusé." });
    var planWs   = getSheetSafe_(ss, "PLANNING");
    var planData = planWs.getDataRange().getValues();
    var mSheet   = getSheetSafe_(ss, "MISSIONS");
    var nb = 0;
    for (var i = 1; i < planData.length; i++) {
      var dateDebut = String(planData[i][2]||"").trim();
      if (dateDebut < "2026-05-25" || dateDebut > "2026-05-30") continue;
      if (String(planData[i][12]||"").trim()) continue; // déjà migré
      var emailDest = String(planData[i][4]||"").trim().toLowerCase();
      if (!emailDest) continue;
      var mNow = new Date();
      var mId  = "M" + (mNow.getTime() + i); // unicité garantie
      mSheet.appendRow([
        mId,
        Utilities.formatDate(mNow, Session.getScriptTimeZone(), "dd/MM/yyyy"),
        Utilities.formatDate(mNow, Session.getScriptTimeZone(), "HH:mm"),
        emailDest,
        String(planData[i][9]||""),
        "",
        String(planData[i][1]||""),
        String(planData[i][6]||""),
        "Attribué",
        "",
        mNow,
        Number(planData[i][11]||3),
        "[Planning] " + String(planData[i][1]||"")
      ]);
      planWs.getRange(i+1, 13).setValue(mId);
      logAction_(p.emailAuteur||"?", p.vieScRole||"?", "Création", "Missions", mId,
        "Migration planning 25-30 mai : " + String(planData[i][1]||"").substring(0,60));
      nb++;
    }
    return createJsonResponse_({ success: true, nb: nb });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// ==========================================
// TROPHEES — GET DATA
// ==========================================

function handleGetTropheeData_(p, ss) {
  const emailUser  = String(p.emailUser  || "").trim().toLowerCase();
  const nomUser    = String(p.nomUser    || "").trim();
  if (!emailUser) return createJsonResponse_({ success: false, message: "emailUser manquant." });

  // Mise en cache 30s par utilisateur : cet endpoint relit 7 feuilles à chaque ouverture,
  // dont HISTORIQUE en entier — trop coûteux pour rester sans cache. Pas d'invalidation
  // ciblée (dérivé de HISTORIQUE, écrit par ~90 handlers) : un TTL court suffit.
  return getEntityCachedJsonResponse_('trophee_data', emailUser, 30, function() {
  try {
    // --- 1. Lire HISTORIQUE et compter par catégorie ---
    var histWs, histData;
    try { histWs = getSheetSafe_(ss, "HISTORIQUE"); histData = histWs.getDataRange().getValues(); }
    catch(e) { histData = []; }

    const XP_MAP = {
      Actions:1, Offres:10, CarnetRoute:5, CarnetEntreprise:15,
      Missions:15, Objectifs:50, Alertes:10, Com:35, Entreprise:25, Etudiant:20, Special:100
    };

    var count = { Actions:0, Offres:0, CarnetRoute:0, CarnetEntreprise:0, Missions:0, Objectifs:0, Alertes:0, Com:0, Entreprise:0, Etudiant:0, Special:0,
                  Regularite:0, Serie:0, Polyvalence:0, Matinal:0 };
    var activeDays = {}, distinctCats = {};
    var tzTroph = Session.getScriptTimeZone();
    var actionRows = [];
    var missionsSelfCreated = 0;

    for (var i = 1; i < histData.length; i++) {
      var row = histData[i];
      var auteur  = String(row[2]||"").trim().toLowerCase();
      var role    = String(row[3]||"").trim();
      var typeAct = String(row[4]||"").trim();
      var cat     = String(row[5]||"").trim();
      var cible   = String(row[6]||"").trim();
      var details = String(row[7]||"").trim();
      var dateVal = row[1];

      // Matcher l'utilisateur (col C = nom ou email)
      var match = (auteur === emailUser) || (auteur === nomUser.toLowerCase()) || (auteur.indexOf(emailUser) !== -1);
      if (!match) continue;

      // Compter Actions (toutes)
      count.Actions++;

      // Catégories spécifiques
      if (cat === 'Offres' && (typeAct === 'Modification' || typeAct === 'Création')) count.Offres++;
      if (cat === 'Carnet de route') count.CarnetRoute++;
      if (cat === 'Note Partenaire') count.CarnetEntreprise++;
      if (cat === 'Missions' && typeAct === 'Modification' && details.toLowerCase().indexOf('clôturé') !== -1) count.Missions++;
      if (cat === 'Missions' && typeAct === 'Création') missionsSelfCreated++;
      if ((cat === 'Alertes Partenaires' || cat === 'Alertes Étudiants') && typeAct === 'Création') count.Alertes++;
      if (cat === 'Com & Événements' && typeAct === 'Création') count.Com++;
      if (cat === 'Entreprise' && typeAct === 'Création') count.Entreprise++;
      if (cat === 'Dossier étudiant' && typeAct === 'Création') count.Etudiant++;

      actionRows.push({
        date: dateVal ? Utilities.formatDate(new Date(dateVal), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm") : "",
        type: typeAct, categorie: cat, cible: cible, details: details
      });

      // Statistiques d'engagement (trophées v2 : régularité, séries, polyvalence, matinal)
      if (dateVal) {
        try {
          var dObj = new Date(dateVal);
          if (!isNaN(dObj.getTime())) {
            var fmt = Utilities.formatDate(dObj, tzTroph, "yyyy-MM-dd|H|m").split("|");
            activeDays[fmt[0]] = true;
            if (Number(fmt[1]) * 60 + Number(fmt[2]) < 8 * 60 + 30) count.Matinal++;
          }
        } catch(eD) {}
      }
      if (cat) distinctCats[cat] = true;
    }

    // Jours actifs distincts, plus longue série de jours ouvrés consécutifs, polyvalence
    var dayKeys = Object.keys(activeDays).sort();
    count.Regularite = dayKeys.length;
    count.Polyvalence = Object.keys(distinctCats).length;
    var bestSerie = 0, curSerie = 0, prevDay = null;
    dayKeys.forEach(function(k) {
      var d = new Date(k + "T12:00:00");
      if (prevDay) {
        var expected = new Date(prevDay.getTime());
        do { expected.setDate(expected.getDate() + 1); } while (expected.getDay() === 0 || expected.getDay() === 6);
        var sameAsExpected = Utilities.formatDate(expected, "UTC", "yyyy-MM-dd") === Utilities.formatDate(d, "UTC", "yyyy-MM-dd");
        curSerie = sameAsExpected ? curSerie + 1 : 1;
      } else { curSerie = 1; }
      if (curSerie > bestSerie) bestSerie = curSerie;
      prevDay = d;
    });
    count.Serie = bestSerie;

    // --- 2. Compter objectifs validés (équipe) ---
    try {
      var objWs = ss.getSheetByName("OBJECTIFS_SEM");
      if (objWs) {
        var objData = objWs.getDataRange().getValues();
        var objValides = 0;
        for (var j = 1; j < objData.length; j++) {
          if (String(objData[j][8]||"").toLowerCase() === 'true' || objData[j][8] === true) objValides++;
        }
        count.Objectifs = objValides;
      }
    } catch(e) {}

    // --- 2b. Missions assignées et clôturées (crédit plein pour l'assigné) ---
    try {
      var missWs = ss.getSheetByName("MISSIONS");
      if (missWs) {
        var missData = missWs.getDataRange().getValues();
        for (var mi = 1; mi < missData.length; mi++) {
          var mDest = String(missData[mi][3]||"").trim().toLowerCase();
          var mStatut = String(missData[mi][8]||"").trim();
          if (mDest === emailUser && mStatut === 'Clôturé') count.Missions++;
        }
      }
    } catch(e) {}
    // 1/3 crédit pour les missions créées de manière autonome
    count.Missions = Math.round(count.Missions + missionsSelfCreated / 3);

    // --- 3. Calculer XP total ---
    var xpTotal = 0;
    for (var cat in XP_MAP) { xpTotal += (count[cat] || 0) * XP_MAP[cat]; }
    if (!__SIMU__) try { PropertiesService.getScriptProperties().setProperty("XP_" + emailUser, String(xpTotal)); } catch (eXp) {} // lu par apparence.gs

    // --- 4. Prefs + ref utilisateur (Personnel) — lu tôt pour le matching TROPHESPEC ---
    var prefs = { pseudo: "", personnageChoisi: "", emblemeChoisi: "", tropheesVus: "" };
    var personnelRow = -1;
    var userRef = "";
    try {
      var persData = getPersonnelDataCached_(ss);
      for (var pr = 1; pr < persData.length; pr++) {
        if (String(persData[pr][6]||"").trim().toLowerCase() === emailUser) {
          personnelRow = pr + 1;
          userRef                = String(persData[pr][0]||"").trim().toLowerCase();
          prefs.pseudo           = String(persData[pr][8]||"");
          prefs.personnageChoisi = String(persData[pr][9]||"");
          prefs.emblemeChoisi    = String(persData[pr][10]||"");
          prefs.tropheesVus      = String(persData[pr][11]||"");
          break;
        }
      }
    } catch(e) {}

    // --- 5. Lire feuille RECOMPENSE ---
    var trophees = [];
    try {
      var recWs = getSheetSafe_(ss, "RECOMPENSE");
      var recData = recWs.getDataRange().getValues();
      const CAT_NORM = {
        'Actions':'Actions','Offres':'Offres','Carnet de route':'CarnetRoute',
        'Carnet entreprise':'CarnetEntreprise','Missions':'Missions','Objectifs':'Objectifs',
        'Alerte':'Alertes','com':'Com','Entreprise':'Entreprise','Etudiant':'Etudiant','Spécial':'Special'
      };
      for (var r = 1; r < recData.length; r++) {
        var catRec = String(recData[r][3]||"").trim();
        if (!catRec) continue;
        var qte = Number(recData[r][4]||0);
        if (!qte) continue;
        var idRec  = recData[r][0] ? String(recData[r][0]).trim() : ('t_'+r);
        var nom    = String(recData[r][1]||"").trim();
        var urlRec = String(recData[r][2]||"").trim();
        var catKey = CAT_NORM[catRec] || catRec;
        var tier   = String(recData[r][5]||"").trim().toLowerCase();
        var unlocked = (count[catKey] || 0) >= qte;
        trophees.push({ id: idRec, nom: nom, url: urlRec, tier: tier, categorie: catRec, catKey: catKey, quantite: qte, unlocked: unlocked, count: count[catKey]||0 });
      }
    } catch(e) {}

    // --- 5b. Catalogue v2 : trophées à paliers (Bronze → Argent → Or → Platine → Diamant → Incandescent)
    //         Défini dans le code (getTropheeCatalogueV2_) et fusionné avec RECOMPENSE.
    //         Un id déjà présent dans RECOMPENSE n'est jamais doublé (le Sheet reste prioritaire).
    try {
      var idsExistants = {};
      trophees.forEach(function(t){ idsExistants[t.id] = true; });
      getTropheeCatalogueV2_().forEach(function(c) {
        c.paliers.forEach(function(pal, idx) {
          var tid = 'v2_' + c.catKey + '_' + (idx + 1);
          if (idsExistants[tid]) return;
          var cur = count[c.catKey] || 0;
          trophees.push({
            id: tid, nom: pal[1], url: "", tier: TROPHEE_TIERS_V2[idx], categorie: c.label, catKey: c.catKey,
            quantite: pal[0], count: cur, unlocked: cur >= pal[0], palier: idx + 1, nbPaliers: c.paliers.length,
            description: c.desc.replace('{n}', pal[0]), v2: true
          });
        });
      });
    } catch(eV2) { console.error('Catalogue trophées v2 : ' + eV2); }

    // --- 6. Lire TROPHESPEC (trophées spéciaux attribués manuellement depuis le Sheet) ---
    try {
      var specWs = ss.getSheetByName("TROPHESPEC");
      if (specWs) {
        var specData = specWs.getDataRange().getValues();
        for (var sp = 1; sp < specData.length; sp++) {
          if (!specData[sp][0]) continue;
          var spId   = String(specData[sp][0]).trim();
          var spNom  = String(specData[sp][1]||"").trim();
          var spUsrs = String(specData[sp][2]||"").trim().toLowerCase();
          var spType = String(specData[sp][3]||"").trim().toLowerCase();
          var spDesc = String(specData[sp][4]||"").trim();
          var spUrl  = String(specData[sp][5]||"").trim();
          if (!spId || !spNom) continue;
          var destList = spUsrs.split(",").map(function(s){ return s.trim(); });
          var isForUser = spUsrs === "tous" || destList.indexOf(emailUser) !== -1 || (userRef && destList.indexOf(userRef) !== -1);
          if (!isForUser) continue;
          var spTier = spType.indexOf("arc") !== -1 ? "arc-en-ciel" : "or";
          trophees.push({ id: spId, nom: spNom, url: spUrl, tier: spTier,
            categorie: "Spécial", catKey: "Special", quantite: 1, count: 1,
            unlocked: true, description: spDesc, isSpecial: true });
        }
      }
    } catch(e) {}

    // --- 7. Lire feuille PERSONNAGE ---
    var personnages = [];
    try {
      var persoWs = getSheetSafe_(ss, "PERSONNAGE");
      var persoData = persoWs.getDataRange().getValues();
      for (var p2 = 1; p2 < persoData.length; p2++) {
        if (!persoData[p2][0] && !persoData[p2][1]) continue;
        var pRef = persoData[p2][0] ? String(persoData[p2][0]).trim() : ('p_'+p2);
        var pNom = String(persoData[p2][1]||"").trim();
        var pUrl = String(persoData[p2][2]||"").trim();
        var pXp  = Number(persoData[p2][3]||0);
        personnages.push({
          ref: pRef, nom: pNom, url: pUrl, xpRequired: pXp,
          unlocked: xpTotal >= pXp
        });
      }
    } catch(e) {}

    var niveau = personnages.filter(function(c){ return c.unlocked; }).length;

    // --- 8. Lire SUIVITROPHEE pour dates d'obtention (réguliers + spéciaux) ---
    var suivi = {};
    try {
      var suiviWs = ss.getSheetByName("SUIVITROPHEE");
      if (!suiviWs) { suiviWs = ss.insertSheet("SUIVITROPHEE"); suiviWs.appendRow(["refpersonnel","idrecompense","datetrophee"]); }
      var suiviData = suiviWs.getDataRange().getValues();
      for (var s = 1; s < suiviData.length; s++) {
        if (String(suiviData[s][0]||"").trim().toLowerCase() === emailUser) {
          suivi[String(suiviData[s][1])] = suiviData[s][2];
        }
      }
    } catch(e) {}

    // Enregistrer nouvelles obtentions (réguliers + spéciaux)
    var newUnlocks = [];
    // Première ouverture après l'arrivée du catalogue v2 : les paliers déjà atteints sont
    // enregistrés en silence (pas de rafale de notifications).
    var v2Bootstrap = !Object.keys(suivi).some(function(k){ return k.indexOf('v2_') === 0; });
    var suiviToAppend = [];
    trophees.forEach(function(t) {
      if (t.unlocked && !suivi[t.id]) {
        if (!(t.v2 && v2Bootstrap)) newUnlocks.push(t.id);
        suiviToAppend.push([emailUser, t.id, new Date()]);
        suivi[t.id] = new Date();
      }
      t.dateObtention = suivi[t.id] ? Utilities.formatDate(new Date(suivi[t.id]), Session.getScriptTimeZone(), "dd/MM/yyyy") : null;
    });
    if (suiviToAppend.length && !__SIMU__) {
      try { suiviWs.getRange(suiviWs.getLastRow() + 1, 1, suiviToAppend.length, 3).setValues(suiviToAppend); } catch(eS) {}
    }

    return createJsonResponse_({
      success: true,
      xpTotal: xpTotal, niveau: niveau, count: count,
      trophees: trophees, personnages: personnages,
      actionRows: actionRows, prefs: prefs, newUnlocks: newUnlocks
    });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
  });
}

// ==========================================
// TROPHEES — CATALOGUE v2 (paliers)
// ==========================================
// Chaque catégorie a 6 paliers. Format palier : [seuil, nom].
// Pour ajouter/renommer un trophée : modifier ce tableau puis déployer (bash deploy.sh).
var TROPHEE_TIERS_V2 = ['bronze', 'argent', 'or', 'platine', 'diamant', 'arc-en-ciel'];

function getTropheeCatalogueV2_() {
  return [
    { catKey:'Actions', label:'Actions', desc:'Réaliser {n} actions dans le CRM.', paliers:[
      [50,'Premiers pas'], [250,'Main sûre'], [1000,'Infatigable'], [2500,'Moteur de l\'équipe'], [5000,'Force tranquille'], [10000,'Légende vivante'] ] },
    { catKey:'Offres', label:'Offres', desc:'Créer ou mettre à jour {n} offres.', paliers:[
      [5,'Chasse aux offres'], [25,'Dénicheur d\'opportunités'], [75,'Pourvoyeur d\'offres'], [150,'Marché ouvert'], [300,'Grand veneur'], [600,'Maître des offres'] ] },
    { catKey:'CarnetRoute', label:'Carnet de route', desc:'Rédiger {n} notes de carnet de route.', paliers:[
      [10,'Carnet ouvert'], [50,'Suivi attentif'], [150,'Boussole'], [400,'Guide de route'], [800,'Phare'], [1500,'Gardien des parcours'] ] },
    { catKey:'CarnetEntreprise', label:'Carnet entreprise', desc:'Rédiger {n} notes partenaires.', paliers:[
      [5,'Premier contact'], [25,'Lien solide'], [75,'Diplomatie'], [150,'Ambassade'], [300,'Grand connecteur'], [600,'Architecte du réseau'] ] },
    { catKey:'Missions', label:'Missions', desc:'Clôturer {n} missions.', paliers:[
      [3,'Mission accomplie'], [15,'Opérationnel'], [40,'Agent d\'élite'], [100,'Commandement'], [200,'Stratège'], [400,'Maître des missions'] ] },
    { catKey:'Objectifs', label:'Objectifs', desc:'{n} objectifs d\'équipe validés.', paliers:[
      [3,'Cap fixé'], [10,'Cap tenu'], [25,'Cap franchi'], [50,'Cap majeur'], [100,'Cap légendaire'], [200,'Au-delà du cap'] ] },
    { catKey:'Alertes', label:'Alertes', desc:'Créer {n} alertes.', paliers:[
      [5,'Vigie'], [25,'Sentinelle'], [75,'Veille active'], [150,'Radar'], [300,'Tour de guet'], [600,'Oracle'] ] },
    { catKey:'Com', label:'Com & Événements', desc:'Créer {n} actions de communication / événements.', paliers:[
      [2,'Première voix'], [10,'Porte-parole'], [25,'Animation'], [50,'Chef d\'orchestre'], [100,'Grande scène'], [200,'Icône'] ] },
    { catKey:'Entreprise', label:'Entreprises', desc:'Créer {n} fiches entreprise.', paliers:[
      [3,'Prospection'], [15,'Bâtisseur de liens'], [40,'Développement'], [100,'Conquête'], [200,'Empire'], [400,'Titan du réseau'] ] },
    { catKey:'Etudiant', label:'Étudiants', desc:'Créer {n} dossiers étudiants.', paliers:[
      [5,'Accueil'], [25,'Recrutement'], [75,'Talent scout'], [150,'Bâtisseur de promos'], [300,'Grand recrutement'], [600,'Faiseur d\'avenirs'] ] },
    { catKey:'Regularite', label:'Régularité', desc:'Être actif {n} jours différents.', paliers:[
      [5,'Présence'], [20,'Assiduité'], [60,'Pilier'], [120,'Roc'], [200,'Inébranlable'], [300,'Éternel'] ] },
    { catKey:'Serie', label:'Séries', desc:'{n} jours ouvrés d\'activité d\'affilée.', paliers:[
      [3,'Lancé'], [5,'En rythme'], [10,'Série d\'or'], [20,'Imparable'], [40,'Marathon'], [60,'Flamme éternelle'] ] },
    { catKey:'Polyvalence', label:'Polyvalence', desc:'Agir dans {n} catégories différentes du CRM.', paliers:[
      [3,'Curiosité'], [5,'Polyvalence'], [8,'Couteau suisse'], [11,'Multitalent'], [14,'Virtuose'], [18,'Esprit universel'] ] },
    { catKey:'Matinal', label:'Lève-tôt', desc:'{n} actions avant 8h30.', paliers:[
      [5,'Lève-tôt'], [25,'Aube'], [75,'Premier café'], [150,'Soleil levant'], [300,'Gardien de l\'aube'], [500,'Maître du matin'] ] }
  ];
}

// ==========================================
// TROPHEES — SAVE PREFS
// ==========================================

function handleSaveTropheePrefs_(p, ss) {
  try {
    const emailUser = String(p.emailUser || "").trim().toLowerCase();
    if (!emailUser) return createJsonResponse_({ success: false, message: "emailUser manquant." });
    var persWs = getSheetSafe_(ss, "Personnel");
    var persData = getPersonnelDataCached_(ss);
    try { CacheService.getScriptCache().remove('personnel_data_v1'); } catch(eC) {}
    bumpEntityCacheVersion_('trophee_data', emailUser);
    for (var i = 1; i < persData.length; i++) {
      if (String(persData[i][6]||"").trim().toLowerCase() === emailUser) {
        var row = i + 1;
        if (p.field === 'pseudo')               persWs.getRange(row, 9).setValue(String(p.val||""));   // col I
        else if (p.field === 'personnageChoisi') persWs.getRange(row, 10).setValue(String(p.val||"")); // col J
        else if (p.field === 'emblemeChoisi')    persWs.getRange(row, 11).setValue(String(p.val||"")); // col K
        return createJsonResponse_({ success: true });
      }
    }
    return createJsonResponse_({ success: false, message: "Utilisateur introuvable." });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// ==========================================
// TROPHEES — MARK VUS
// ==========================================

function handleMarkTropheesVus_(p, ss) {
  try {
    const emailUser = String(p.emailUser || "").trim().toLowerCase();
    if (!emailUser) return createJsonResponse_({ success: false, message: "emailUser manquant." });
    var persWs = getSheetSafe_(ss, "Personnel");
    var persData = getPersonnelDataCached_(ss);
    for (var i = 1; i < persData.length; i++) {
      if (String(persData[i][6]||"").trim().toLowerCase() === emailUser) {
        persWs.getRange(i + 1, 12).setValue(new Date().toISOString()); // col L
        return createJsonResponse_({ success: true });
      }
    }
    return createJsonResponse_({ success: false, message: "Utilisateur introuvable." });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// ==========================================
// ALTERNANTS — DÉTACHEMENT BIDIRECTIONNEL
// ==========================================

function handleDetachStudentFromEnterprise_(p, ss) {
  try {
    var idEtu = String(p.idEtu || "").trim().toUpperCase();
    var sheet = getSheetSafe_(ss, "ETUDIANTS");
    var data = sheet.getDataRange().getValues();
    var rowIndex = -1;
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim().toUpperCase() === idEtu) { rowIndex = i + 1; break; }
    }
    if (rowIndex === -1) return createJsonResponse_({ success: false, message: "Étudiant introuvable." });

    var oldRow = data[rowIndex - 1];
    var oldIdEnt = String(oldRow[11] || "").trim();
    var oldNomEnt = String(oldRow[21] || "").trim();
    if (!oldIdEnt) return createJsonResponse_({ success: false, message: "Aucune entreprise liée à cet étudiant." });

    _saveAncienLien_(ss, {
      idEtu: idEtu,
      nom: String(oldRow[2]||""),
      prenom: String(oldRow[3]||""),
      classe: String(oldRow[14]||""),
      campus: String(oldRow[22]||""),
      idEnt: oldIdEnt,
      nomEnt: oldNomEnt,
      motif: "Retrait manuel"
    });

    sheet.getRange(rowIndex, 12, 1, 2).setValues([["", ""]]); // colonnes 12-13 (id_ent, id_cont)
    sheet.getRange(rowIndex, 22).setValue("");

    var auteur = p.emailAuteur || p.idAuteur || "?";
    var nomEtu = String(oldRow[3]||"") + " " + String(oldRow[2]||"");
    logAction_(auteur, p.roleAuteur||"?", "Modification", "Dossier étudiant", idEtu,
      auteur + " a retiré l'entreprise « " + oldNomEnt + " » du dossier de " + nomEtu + " — Mouvement enregistré dans Anciens alternants");
    logAction_(auteur, p.roleAuteur||"?", "Création", "AncienAlternant", idEtu,
      nomEtu + " quitte « " + oldNomEnt + " » (retrait depuis dossier étudiant)");
    _invalidatePartnersCache_();
    _invalidatePartnerDetailsCache_(oldIdEnt);
    _invalidateStudentDetailsCache_(idEtu);

    return createJsonResponse_({ success: true, oldEntreprise: oldNomEnt, oldIdEnt: oldIdEnt, nomEtu: nomEtu });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// ==========================================
// GED — NAVIGATION SOUS-DOSSIERS
// ==========================================

function handleGedGetSubfolder_(p, ss) {
  try {
    if (!p.folderId) return createJsonResponse_({ success: false, message: "folderId manquant." });
    var folder = DriveApp.getFolderById(p.folderId);
    var files = [], fichesPos = _fpRegistreParFichier_(ss);
    var fils = folder.getFiles();
    while (fils.hasNext()) {
      var f = fils.next();
      files.push(_gedFichierInfo_(f, fichesPos));
    }
    files.sort(function(a,b){ return String(b.tri).localeCompare(String(a.tri)); });
    var subfolders = [];
    var subs = folder.getFolders();
    while (subs.hasNext()) {
      var sf = subs.next();
      subfolders.push({ id: sf.getId(), name: sf.getName(), url: sf.getUrl() });
    }
    return createJsonResponse_({ success: true, folderName: folder.getName(), folderId: p.folderId, files: files, subfolders: subfolders });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// ==========================================
// SALLES & SIMULATIONS
// ==========================================

function _getSallesSheet_(ss) {
  var ws = ss.getSheetByName("Classe");
  if (!ws) throw new Error("Onglet 'Classe' introuvable.");
  return ws;
}

function _getSimulationsSheet_(ss) {
  var ws = ss.getSheetByName("Simulations");
  if (!ws) {
    ws = ss.insertSheet("Simulations");
    ws.appendRow(["ID","Titre","DateDebut","DateFin","Data","SavedAt"]);
    ws.setFrozenRows(1);
    ws.hideSheet();
  }
  return ws;
}

function _countStudentsByClasse_(ss) {
  var map = {};
  try {
    var ws = getSheetSafe_(ss, "ETUDIANTS");
    var data = ws.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      var classe = String(data[i][14]||"").trim();
      var statut = String(data[i][20]||"").trim();
      if (!classe || /^SORTIE/.test(statut) || statut === "PROSPECT") continue;
      map[classe] = (map[classe]||0) + 1;
    }
  } catch(e) {}
  return map;
}

function handleGetSalles_(p, ss) {
  try {
    var ws = _getSallesSheet_(ss);
    var data = ws.getDataRange().getValues();
    var classeCount = _countStudentsByClasse_(ss);
    var rows = [];
    for (var i = 1; i < data.length; i++) {
      var campus = String(data[i][0]||"").trim();
      var numsalle = String(data[i][1]||"").trim();
      if (!campus && !numsalle) continue;
      var capacite = parseInt(data[i][2])||0;
      var classeDebut = String(data[i][3]||"").trim();
      var effectifDebut = classeDebut ? (classeCount[classeDebut]||0) : (parseInt(data[i][4])||0);
      var classeFin = String(data[i][6]||"").trim();
      var effectifFin = classeFin ? (classeCount[classeFin]||0) : (parseInt(data[i][7])||0);
      var tauxDebut = capacite > 0 && effectifDebut > 0 ? Math.round(effectifDebut/capacite*100) : 0;
      var tauxFin   = capacite > 0 && effectifFin > 0   ? Math.round(effectifFin/capacite*100)   : 0;
      rows.push({
        id: campus + "||" + numsalle,
        campus: campus, numsalle: numsalle, capacite: capacite,
        classeDebut: classeDebut, effectifDebut: effectifDebut, tauxDebut: tauxDebut,
        classeFin: classeFin, effectifFin: effectifFin, tauxFin: tauxFin,
        commentaire: String(data[i][9]||"").trim(),
        _row: i + 1
      });
    }
    return createJsonResponse_({ success: true, data: rows });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleSaveSalle_(p, ss) {
  try {
    if (["Super-admin", "Pédagogie", "Administratif"].indexOf(String(p.vieScRole || "")) === -1)   // tous ceux qui ont accès aux Salles (déc. 2026)
      return createJsonResponse_({ success: false, message: "Accès refusé." });
    var ws = _getSallesSheet_(ss);
    var data = ws.getDataRange().getValues();
    var classeCount = _countStudentsByClasse_(ss);
    var campus = String(p.campus||"").trim();
    var numsalle = String(p.numsalle||"").trim();
    var capacite = parseInt(p.capacite)||0;
    var classeDebut = String(p.classeDebut||"").trim();
    var classeFin = String(p.classeFin||"").trim();
    var effectifDebut = classeDebut ? (classeCount[classeDebut]||0) : 0;
    var effectifFin   = classeFin   ? (classeCount[classeFin]||0)   : 0;
    var tauxDebut = capacite > 0 && effectifDebut > 0 ? Math.round(effectifDebut/capacite*100) : 0;
    var tauxFin   = capacite > 0 && effectifFin   > 0 ? Math.round(effectifFin/capacite*100)   : 0;
    var commentaire = String(p.commentaire||"").trim();
    // Find existing row to update
    var oldId = String(p.id||"");
    var parts = oldId.split("||");
    var oldCampus = parts[0]||"", oldNum = parts[1]||"";
    var found = false;
    for (var i = 1; i < data.length; i++) {
      var rc = String(data[i][0]||"").trim(), rn = String(data[i][1]||"").trim();
      if (rc === oldCampus && rn === oldNum) {
        ws.getRange(i+1, 1, 1, 10).setValues([[campus, numsalle, capacite, classeDebut, effectifDebut, tauxDebut+'%', classeFin, effectifFin, tauxFin+'%', commentaire]]);
        found = true; break;
      }
    }
    if (!found) {
      ws.appendRow([campus, numsalle, capacite, classeDebut, effectifDebut, tauxDebut+'%', classeFin, effectifFin, tauxFin+'%', commentaire]);
    }
    try { logAction_(p.nomAuteur || p.emailAuteur || "", p.vieScRole || "", found ? "Modification" : "Création", "Vie scolaire — Salles", campus + "||" + numsalle, "Salle " + numsalle + " (" + campus + ") : capacité " + capacite + " place(s)"); } catch (eL) {}
    return createJsonResponse_({ success: true });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleDeleteSalle_(p, ss) {
  try {
    if (p.vieScRole !== "Super-admin" && p.vieScRole !== "Pédagogie")
      return createJsonResponse_({ success: false, message: "Accès refusé." });
    var ws = _getSallesSheet_(ss);
    var data = ws.getDataRange().getValues();
    var parts = String(p.id||"").split("||");
    var campus = parts[0]||"", numsalle = parts[1]||"";
    for (var i = data.length - 1; i >= 1; i--) {
      if (String(data[i][0]||"").trim() === campus && String(data[i][1]||"").trim() === numsalle) {
        ws.deleteRow(i+1); return createJsonResponse_({ success: true });
      }
    }
    return createJsonResponse_({ success: false, message: "Salle introuvable." });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function _fmtDateStr_(val) {
  if (!val) return "";
  if (val instanceof Date) return Utilities.formatDate(val, Session.getScriptTimeZone(), "yyyy-MM-dd");
  var s = String(val).trim();
  // Si format dd/MM/yyyy, convertir
  var m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return m[3]+"-"+m[2].padStart(2,"0")+"-"+m[1].padStart(2,"0");
  return s;
}

function handleGetSimulations_(p, ss) {
  try {
    var ws = _getSimulationsSheet_(ss);
    var data = ws.getDataRange().getValues();
    var rows = [];
    for (var i = 1; i < data.length; i++) {
      if (!data[i][0]) continue;
      rows.push({
        id: String(data[i][0]), titre: String(data[i][1]||""),
        dateDebut: _fmtDateStr_(data[i][2]),
        dateFin: _fmtDateStr_(data[i][3]),
        data: String(data[i][4]||"{}"), savedAt: String(data[i][5]||"")
      });
    }
    rows.reverse();
    return createJsonResponse_({ success: true, data: rows });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleSaveSimulation_(p, ss) {
  try {
    if (p.vieScRole !== "Super-admin" && p.vieScRole !== "Pédagogie")
      return createJsonResponse_({ success: false, message: "Accès refusé." });
    var ws = _getSimulationsSheet_(ss);
    var data = ws.getDataRange().getValues();
    var now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm");
    var id = String(p.id||"").trim();
    if (id) {
      for (var i = 1; i < data.length; i++) {
        if (String(data[i][0]) === id) {
          ws.getRange(i+1, 1, 1, 6).setValues([[id, p.titre||"", p.dateDebut||"", p.dateFin||"", p.data||"{}", now]]);
          return createJsonResponse_({ success: true, id: id });
        }
      }
    }
    id = "SIM-" + Date.now();
    ws.appendRow([id, p.titre||"", p.dateDebut||"", p.dateFin||"", p.data||"{}", now]);
    return createJsonResponse_({ success: true, id: id });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleDeleteSimulation_(p, ss) {
  try {
    if (p.vieScRole !== "Super-admin" && p.vieScRole !== "Pédagogie")
      return createJsonResponse_({ success: false, message: "Accès refusé." });
    var ws = _getSimulationsSheet_(ss);
    var data = ws.getDataRange().getValues();
    for (var i = data.length - 1; i >= 1; i--) {
      if (String(data[i][0]) === String(p.id||"")) {
        ws.deleteRow(i+1); return createJsonResponse_({ success: true });
      }
    }
    return createJsonResponse_({ success: false, message: "Simulation introuvable." });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// ==========================================
// SUIVI EXB
// ==========================================

function _getSuiviEXBSheet_(ss) {
  var ws = ss.getSheetByName("SuiviEXB");
  if (!ws) throw new Error("Onglet 'SuiviEXB' introuvable.");
  return ws;
}

function handleGetSuiviEXB_(p, ss) {
  try {
    var ws = _getSuiviEXBSheet_(ss);
    var data = ws.getDataRange().getValues();
    var rows = [];
    for (var i = 1; i < data.length; i++) {
      if (!data[i][0] && !data[i][1]) continue;
      rows.push({
        id: "EXB-" + i,
        refexb:      String(data[i][0]||"").trim(),
        classe:      String(data[i][1]||"").trim(),
        matiere:     String(data[i][2]||"").trim(),
        formateur:   String(data[i][3]||"").trim(),
        sujet:       String(data[i][4]||"").trim(),
        corrige:     String(data[i][5]||"").trim(),
        impression:  String(data[i][6]||"").trim(),
        commentaire: String(data[i][7]||"").trim(),
        sujetFileId: String(data[i][8]||"").trim(),
        sujetUrl:    String(data[i][9]||"").trim(),
        corrigeFileId:String(data[i][10]||"").trim(),
        corrigeUrl:  String(data[i][11]||"").trim(),
        _row: i + 1
      });
    }
    return createJsonResponse_({ success: true, data: rows });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleSaveSuiviEXB_(p, ss) {
  try {
    if (p.vieScRole !== "Super-admin" && p.vieScRole !== "Pédagogie")
      return createJsonResponse_({ success: false, message: "Accès refusé." });
    var ws = _getSuiviEXBSheet_(ss);
    var data = ws.getDataRange().getValues();
    var row = [
      String(p.refexb||""), String(p.classe||""), String(p.matiere||""), String(p.formateur||""),
      String(p.sujet||""), String(p.corrige||""), String(p.impression||""), String(p.commentaire||""),
      String(p.sujetFileId||""), String(p.sujetUrl||""), String(p.corrigeFileId||""), String(p.corrigeUrl||"")
    ];
    var idStr = String(p.id||"");
    if (idStr.startsWith("EXB-")) {
      var rowIdx = parseInt(idStr.slice(4));
      if (rowIdx >= 1 && rowIdx < data.length) {
        ws.getRange(rowIdx+1, 1, 1, 12).setValues([row]);
        return createJsonResponse_({ success: true });
      }
    }
    ws.appendRow(row);
    return createJsonResponse_({ success: true });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// Génération batch depuis le backend (lit ETUDIANTS directement → fiable même si front pas chargé)
function handleCreateEXBBatchByTypo_(p, ss) {
  try {
    if (p.vieScRole !== "Super-admin" && p.vieScRole !== "Pédagogie")
      return createJsonResponse_({ success: false, message: "Accès refusé." });
    var typo = String(p.typo || "").trim();
    var refexb = String(p.refexb || "").trim();
    if (!typo || !refexb) return createJsonResponse_({ success: false, message: "Paramètres manquants (typo, refexb)." });

    // Lire les entrées existantes pour éviter les doublons
    var exbWs = _getSuiviEXBSheet_(ss);
    var exbData = exbWs.getDataRange().getValues();
    var existing = new Set();
    for (var i = 1; i < exbData.length; i++) {
      existing.add(String(exbData[i][0]) + '||' + String(exbData[i][1]) + '||' + String(exbData[i][2]));
    }

    var toCreate = [];
    var emptyRow = function(classe, matiere) {
      return [refexb, classe, matiere, '', '', '', '', '', '', '', '', ''];
    };

    if (typo === '1') {
      // ── BTS CG : lire les classes depuis ETUDIANTS ──────────────
      var etuWs = getSheetSafe_(ss, "ETUDIANTS");
      var etuData = etuWs.getDataRange().getValues();
      var btsClasses = [];
      var btsSet = new Set();
      for (var j = 1; j < etuData.length; j++) {
        var classe = String(etuData[j][14] || "").trim(); // colonne O = classe
        var sortie  = String(etuData[j][18] || "").trim(); // colonne S = sortie
        if (sortie) continue; // ignorer étudiants sortis
        if (/bts\s*cg/i.test(classe) && !btsSet.has(classe)) {
          btsSet.add(classe); btsClasses.push(classe);
        }
      }
      btsClasses.sort();
      var btsMatieres = ['Math', 'Anglais', 'CGE', 'CEJM', 'E5', 'Oraux PROS'];
      btsClasses.forEach(function(cl) {
        btsMatieres.forEach(function(mat) {
          var k = refexb + '||' + cl + '||' + mat;
          if (!existing.has(k)) toCreate.push(emptyRow(cl, mat));
        });
      });

      // ── DCG : UE 1 à UE 12, classe = "DCG" ─────────────────────
      var dcgMatieres = ['UE 1','UE 2','UE 3','UE 4','UE 5','UE 6','UE 7','UE 8','UE 9','UE 10','UE 11','UE 12'];
      dcgMatieres.forEach(function(mat) {
        var k = refexb + '||DCG||' + mat;
        if (!existing.has(k)) toCreate.push(emptyRow('DCG', mat));
      });

    } else if (typo === '2') {
      // DSCG : classes depuis ETUDIANTS + matières refMatieres
      var etuWs2 = getSheetSafe_(ss, "ETUDIANTS");
      var etuData2 = etuWs2.getDataRange().getValues();
      var dscgSet = new Set();
      for (var k2 = 1; k2 < etuData2.length; k2++) {
        var cl2 = String(etuData2[k2][14] || "").trim();
        if (/dscg/i.test(cl2)) dscgSet.add(cl2);
      }
      // Matières DSCG hardcodées (UE 1-7)
      var dscgMatieres = ['UE 1','UE 2','UE 3','UE 4','UE 5','UE 6','UE 7'];
      [...dscgSet].sort().forEach(function(cl) {
        dscgMatieres.forEach(function(mat) {
          var k = refexb + '||' + cl + '||' + mat;
          if (!existing.has(k)) toCreate.push(emptyRow(cl, mat));
        });
      });

    } else if (typo === '3') {
      // Autres filières
      var etuWs3 = getSheetSafe_(ss, "ETUDIANTS");
      var etuData3 = etuWs3.getDataRange().getValues();
      var otherSet = new Set();
      for (var k3 = 1; k3 < etuData3.length; k3++) {
        var cl3 = String(etuData3[k3][14] || "").trim();
        var sortie3 = String(etuData3[k3][18] || "").trim();
        if (sortie3) continue;
        if (cl3 && !/bts\s*cg/i.test(cl3) && !/dcg/i.test(cl3) && !/dscg/i.test(cl3)) otherSet.add(cl3);
      }
      [...otherSet].sort().forEach(function(cl) {
        var k = refexb + '||' + cl + '||(à définir)';
        if (!existing.has(k)) toCreate.push(emptyRow(cl, '(à définir)'));
      });

    } else {
      return createJsonResponse_({ success: false, message: "Typo inconnue : " + typo });
    }

    if (!toCreate.length) return createJsonResponse_({ success: true, created: 0, refexb: refexb });

    toCreate.forEach(function(row) { exbWs.appendRow(row); });
    return createJsonResponse_({ success: true, created: toCreate.length, refexb: refexb });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleCreateEXBBatch_(p, ss) {
  try {
    if (p.vieScRole !== "Super-admin" && p.vieScRole !== "Pédagogie")
      return createJsonResponse_({ success: false, message: "Accès refusé." });
    var ws = _getSuiviEXBSheet_(ss);
    var items = p.items || [];
    var created = 0;
    items.forEach(function(item) {
      ws.appendRow([String(item.refexb||""), String(item.classe||""), String(item.matiere||""), String(item.formateur||""),
        String(item.sujet||""), String(item.corrige||""), String(item.impression||""), String(item.commentaire||""),
        "","","",""]);
      created++;
    });
    return createJsonResponse_({ success: true, created: created });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleUploadEXBFile_(p, ss) {
  try {
    if (!p.base64Data || !p.fileName || !p.mimeType)
      return createJsonResponse_({ success: false, message: "Paramètres manquants." });
    var blob = Utilities.newBlob(Utilities.base64Decode(p.base64Data), p.mimeType, p.fileName);
    var folder;
    if (p.folderId) {
      try { folder = DriveApp.getFolderById(p.folderId); } catch(e) {}
    }
    if (!folder) {
      // Créer / utiliser le dossier "EXB_Documents" dans le dossier GED COM
      try {
        var root = DriveApp.getFolderById(FOLDER_ID_COM);
        var it = root.getFoldersByName("EXB_Documents");
        folder = it.hasNext() ? it.next() : root.createFolder("EXB_Documents");
      } catch(e) {
        folder = DriveApp.getRootFolder();
      }
    }
    var file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return createJsonResponse_({ success: true, id: file.getId(), url: file.getUrl(), name: file.getName() });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleDeleteSuiviEXB_(p, ss) {
  try {
    if (p.vieScRole !== "Super-admin" && p.vieScRole !== "Pédagogie")
      return createJsonResponse_({ success: false, message: "Accès refusé." });
    var ws = _getSuiviEXBSheet_(ss);
    var data = ws.getDataRange().getValues();
    var idStr = String(p.id||"");
    if (idStr.startsWith("EXB-")) {
      var rowIdx = parseInt(idStr.slice(4));
      if (rowIdx >= 1 && rowIdx < data.length) {
        ws.deleteRow(rowIdx+1); return createJsonResponse_({ success: true });
      }
    }
    return createJsonResponse_({ success: false, message: "Entrée introuvable." });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleDeleteEXBSession_(p, ss) {
  try {
    if (p.vieScRole !== "Super-admin" && p.vieScRole !== "Pédagogie")
      return createJsonResponse_({ success: false, message: "Accès refusé." });
    var ws = _getSuiviEXBSheet_(ss);
    var data = ws.getDataRange().getValues();
    var ids = Array.isArray(p.ids) ? p.ids.map(String) : [];
    // Extraire les index de lignes (tri décroissant pour supprimer sans décalage)
    var rowsToDelete = [];
    ids.forEach(function(idStr) {
      if (idStr.startsWith("EXB-")) {
        var rowIdx = parseInt(idStr.slice(4));
        if (rowIdx >= 1 && rowIdx < data.length) rowsToDelete.push(rowIdx + 1);
      }
    });
    rowsToDelete.sort(function(a,b){return b-a;});
    rowsToDelete.forEach(function(row){ ws.deleteRow(row); });
    return createJsonResponse_({ success: true, deleted: rowsToDelete.length });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// ==========================================
// MMOK — RÉSEAUX SOCIAUX
// ==========================================

function _getMMOKSheet_(ss) {
  var ws = ss.getSheetByName("MMOK");
  if (!ws) throw new Error("Onglet 'MMOK' introuvable.");
  return ws;
}

function handleGetMMOK_(p, ss) {
  try {
    if (p.vieScRole !== "Super-admin")
      return createJsonResponse_({ success: false, message: "Accès Super-admin requis." });
    var ws = _getMMOKSheet_(ss);
    var data = ws.getDataRange().getValues();
    var rows = [];
    for (var i = 1; i < data.length; i++) {
      if (!data[i][0] && !data[i][1] && !data[i][4]) continue;
      var dp = data[i][3], dr = data[i][6];
      rows.push({
        id: "MMOK-" + i,
        refpost:    String(data[i][0]||"").trim(),
        plateforme: String(data[i][1]||"").trim(),
        sujet:      String(data[i][2]||"").trim(),
        datePrevue: dp instanceof Date ? Utilities.formatDate(dp, Session.getScriptTimeZone(), "yyyy-MM-dd") : String(dp||"").trim(),
        ideeContenu:String(data[i][4]||"").trim(),
        contenu:    String(data[i][5]||"").trim(),
        dateReelle: dr instanceof Date ? Utilities.formatDate(dr, Session.getScriptTimeZone(), "yyyy-MM-dd") : String(dr||"").trim(),
        etat:       String(data[i][7]||"").trim(),
        theme:      String(data[i][8]||"").trim(),
        lien:       String(data[i][9]||"").trim(),
        visuals:    String(data[i][10]||"").trim(),
        _row: i + 1
      });
    }
    return createJsonResponse_({ success: true, data: rows });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleSaveMMOK_(p, ss) {
  try {
    if (p.vieScRole !== "Super-admin")
      return createJsonResponse_({ success: false, message: "Accès Super-admin requis." });
    var ws = _getMMOKSheet_(ss);
    var data = ws.getDataRange().getValues();
    var refpost = String(p.refpost||"").trim() || ("MMOK-" + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyyMMdd-HHmmss"));
    var row = [refpost, String(p.plateforme||""), String(p.sujet||""), String(p.datePrevue||""), String(p.ideeContenu||""), String(p.contenu||""), String(p.dateReelle||""), String(p.etat||"Planifié"), String(p.theme||""), String(p.lien||""), String(p.visuals||"")];
    var idStr = String(p.id||"");
    if (idStr.startsWith("MMOK-")) {
      var rowIdx = parseInt(idStr.slice(5));
      if (rowIdx >= 1 && rowIdx < data.length) {
        ws.getRange(rowIdx+1, 1, 1, 11).setValues([row]);
        return createJsonResponse_({ success: true });
      }
    }
    ws.appendRow(row);
    return createJsonResponse_({ success: true });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleDeleteMMOK_(p, ss) {
  try {
    if (p.vieScRole !== "Super-admin")
      return createJsonResponse_({ success: false, message: "Accès Super-admin requis." });
    var ws = _getMMOKSheet_(ss);
    var data = ws.getDataRange().getValues();
    var idStr = String(p.id||"");
    if (idStr.startsWith("MMOK-")) {
      var rowIdx = parseInt(idStr.slice(5));
      if (rowIdx >= 1 && rowIdx < data.length) {
        ws.deleteRow(rowIdx+1); return createJsonResponse_({ success: true });
      }
    }
    return createJsonResponse_({ success: false, message: "Post introuvable." });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// ==========================================
// MMOK — RAPPELS AUTOMATIQUES J-1 ET JOUR J
// ==========================================

function sendMMOKReminders() {
  try {
    var ss   = SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ");
    var ws   = _getMMOKSheet_(ss);
    var data = ws.getDataRange().getValues();
    var tz   = Session.getScriptTimeZone();
    var now  = new Date();
    var today    = Utilities.formatDate(now, tz, "yyyy-MM-dd");
    var tomorrow = Utilities.formatDate(new Date(now.getTime() + 86400000), tz, "yyyy-MM-dd");

    var postsToday = [], postsTomorrow = [];
    for (var i = 1; i < data.length; i++) {
      if (!data[i][0] && !data[i][1]) continue;
      var dp = data[i][3];
      var dpStr = dp instanceof Date ? Utilities.formatDate(dp, tz, "yyyy-MM-dd") : String(dp||"").trim();
      var etat = String(data[i][7]||"").trim();
      if (etat === "Publié" || etat === "Annulé") continue;
      var item = {
        refpost:    String(data[i][0]||"").trim(),
        plateforme: String(data[i][1]||"").trim(),
        sujet:      String(data[i][2]||"").trim(),
        theme:      String(data[i][8]||"").trim(),
        etat:       etat
      };
      if (dpStr === today)    postsToday.push(item);
      if (dpStr === tomorrow) postsTomorrow.push(item);
    }

    if (postsTomorrow.length > 0) {
      var lignes = postsTomorrow.map(function(it) {
        return '- ' + it.refpost + ' | ' + it.plateforme + (it.sujet ? ' | Sujet : ' + it.sujet : '') + (it.theme ? ' | Theme : ' + it.theme : '');
      }).join('\n');
      var html = '<div style="font-family:Arial,sans-serif;max-width:600px;margin:auto;padding:20px">'
        + '<div style="background:#1A4E8A;color:#fff;padding:20px 24px;border-radius:8px 8px 0 0">'
        + '<h2 style="margin:0;font-size:18px">Rappel J-1 — Publication prevue demain</h2>'
        + '<p style="margin:6px 0 0;font-size:12px;opacity:.8">CRM HECG — Rappel automatique</p></div>'
        + '<div style="background:#fff;border:1px solid #e5e7eb;padding:20px 24px;border-radius:0 0 8px 8px">'
        + '<p style="font-size:14px">Les posts suivants sont prevus pour demain :</p>'
        + '<table style="width:100%;border-collapse:collapse;font-size:13px">'
        + '<tr style="background:#f8fafc"><th style="padding:8px;text-align:left;border-bottom:1px solid #e5e7eb">REFPOST</th><th style="padding:8px;text-align:left;border-bottom:1px solid #e5e7eb">Plateforme</th><th style="padding:8px;text-align:left;border-bottom:1px solid #e5e7eb">Sujet</th><th style="padding:8px;text-align:left;border-bottom:1px solid #e5e7eb">Theme</th></tr>'
        + postsTomorrow.map(function(it) {
            return '<tr style="border-bottom:1px solid #f1f5f9"><td style="padding:8px;font-weight:700">' + it.refpost + '</td><td style="padding:8px">' + it.plateforme + '</td><td style="padding:8px">' + (it.sujet||'—') + '</td><td style="padding:8px;font-weight:700;color:#1A4E8A">' + (it.theme||'—') + '</td></tr>';
          }).join('')
        + '</table>'
        + '<p style="margin-top:16px;font-size:12px;color:#9ca3af">Rappel automatique envoye la veille de chaque date previsionnelle — CRM HECG</p>'
        + '</div></div>';
      GmailApp.sendEmail(SENDER_EMAIL, "Rappel J-1 — " + postsTomorrow.length + " post(s) a publier demain", "", { htmlBody: html, name: "CRM HECG — Automatique", from: SENDER_EMAIL });
    }

    if (postsToday.length > 0) {
      var html2 = '<div style="font-family:Arial,sans-serif;max-width:600px;margin:auto;padding:20px">'
        + '<div style="background:#dc2626;color:#fff;padding:20px 24px;border-radius:8px 8px 0 0">'
        + '<h2 style="margin:0;font-size:18px">Rappel Jour J — Publication prevue aujourd\'hui</h2>'
        + '<p style="margin:6px 0 0;font-size:12px;opacity:.8">CRM HECG — Rappel automatique</p></div>'
        + '<div style="background:#fff;border:1px solid #e5e7eb;padding:20px 24px;border-radius:0 0 8px 8px">'
        + '<p style="font-size:14px">Les posts suivants sont prevus pour <strong>aujourd\'hui</strong> :</p>'
        + '<table style="width:100%;border-collapse:collapse;font-size:13px">'
        + '<tr style="background:#fef2f2"><th style="padding:8px;text-align:left;border-bottom:1px solid #fecaca">REFPOST</th><th style="padding:8px;text-align:left;border-bottom:1px solid #fecaca">Plateforme</th><th style="padding:8px;text-align:left;border-bottom:1px solid #fecaca">Sujet</th><th style="padding:8px;text-align:left;border-bottom:1px solid #fecaca">Theme</th></tr>'
        + postsToday.map(function(it) {
            return '<tr style="border-bottom:1px solid #f1f5f9"><td style="padding:8px;font-weight:700">' + it.refpost + '</td><td style="padding:8px">' + it.plateforme + '</td><td style="padding:8px">' + (it.sujet||'—') + '</td><td style="padding:8px;font-weight:700;color:#dc2626">' + (it.theme||'—') + '</td></tr>';
          }).join('')
        + '</table>'
        + '<p style="margin-top:16px;font-size:12px;color:#9ca3af">Rappel automatique envoye le jour J de chaque date previsionnelle — CRM HECG</p>'
        + '</div></div>';
      GmailApp.sendEmail(SENDER_EMAIL, "Rappel Jour J — " + postsToday.length + " post(s) a publier aujourd'hui", "", { htmlBody: html2, name: "CRM HECG — Automatique", from: SENDER_EMAIL });
    }
  } catch(e) { Logger.log("Erreur sendMMOKReminders : " + e.toString()); }
}

function setupMMOKReminderTrigger() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'sendMMOKReminders') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('sendMMOKReminders').timeBased().everyDays(1).atHour(8).create();
  Logger.log("Trigger sendMMOKReminders cree : tous les jours a 8h");
}

// ==========================================
// SUIVI POST COM — RÉSEAUX SOCIAUX COM & ÉVÉNEMENT
// ==========================================

function _getSuiviPostComSheet_(ss) {
  var ws = ss.getSheetByName("suivipostcom");
  if (!ws) throw new Error("Onglet 'suivipostcom' introuvable.");
  return ws;
}

function _parseSPCJson_(raw) {
  try { return JSON.parse(String(raw||'[]')); } catch(e) { return []; }
}

function handleGetSuiviPostCom_(p, ss) {
  try {
    var ws = _getSuiviPostComSheet_(ss);
    var data = ws.getDataRange().getValues();
    var rows = [];
    for (var i = 1; i < data.length; i++) {
      if (!data[i][0] && !data[i][1] && !data[i][4]) continue;
      var dp = data[i][3], dr = data[i][6], db = data[i][10];
      rows.push({
        id:               "SPC-" + i,
        refpost:          String(data[i][0]||"").trim(),
        plateforme:       String(data[i][1]||"").trim(),
        theme:            String(data[i][2]||"").trim(),
        datePrevue:       dp instanceof Date ? Utilities.formatDate(dp, Session.getScriptTimeZone(), "yyyy-MM-dd") : String(dp||"").trim(),
        ideeContenu:      String(data[i][4]||"").trim(),
        contenu:          String(data[i][5]||"").trim(),
        dateReelle:       dr instanceof Date ? Utilities.formatDate(dr, Session.getScriptTimeZone(), "yyyy-MM-dd") : String(dr||"").trim(),
        etat:             String(data[i][7]||"").trim(),
        themeProg:        String(data[i][8]||"").trim(),
        visuals:          String(data[i][9]||"").trim(),
        dateButoir:       db instanceof Date ? Utilities.formatDate(db, Session.getScriptTimeZone(), "yyyy-MM-dd") : String(db||"").trim(),
        validationEtat:   String(data[i][11]||"En attente").trim(),
        carnetEchanges:   _parseSPCJson_(data[i][12]),
        historiqueStatuts:_parseSPCJson_(data[i][13]),
        _row: i + 1
      });
    }
    return createJsonResponse_({ success: true, data: rows });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleSaveSuiviPostCom_(p, ss) {
  try {
    var ws = _getSuiviPostComSheet_(ss);
    var data = ws.getDataRange().getValues();
    var refpost = String(p.refpost||"").trim() || ("SPC-" + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyyMMdd-HHmmss"));
    var newValidationEtat = String(p.validationEtat||"En attente").trim();
    var isNew = true;
    var existingCarnet = "[]";
    var existingHistorique = "[]";
    var oldValidationEtat = "";

    var idStr = String(p.id||"");
    var rowIdx = -1;
    if (idStr.startsWith("SPC-")) {
      rowIdx = parseInt(idStr.slice(4));
      if (rowIdx >= 1 && rowIdx < data.length) {
        isNew = false;
        oldValidationEtat = String(data[rowIdx][11]||"En attente").trim();
        existingCarnet    = String(data[rowIdx][12]||"[]");
        existingHistorique= String(data[rowIdx][13]||"[]");
      }
    }

    // Historique des statuts de validation
    var historiqueStatuts = _parseSPCJson_(existingHistorique);
    if (isNew || oldValidationEtat !== newValidationEtat) {
      historiqueStatuts.push({
        date:       Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm"),
        auteur:     String(p.nomAuteur || p.idAuteur || "Inconnu"),
        ancienEtat: isNew ? "" : oldValidationEtat,
        nouvelEtat: newValidationEtat
      });
    }

    var row = [
      refpost,
      String(p.plateforme||""),
      String(p.theme||""),
      String(p.datePrevue||""),
      String(p.ideeContenu||""),
      String(p.contenu||""),
      String(p.dateReelle||""),
      String(p.etat||"Planifié"),
      String(p.themeProg||""),
      String(p.visuals||""),
      String(p.dateButoir||""),
      newValidationEtat,
      existingCarnet,
      JSON.stringify(historiqueStatuts)
    ];

    if (!isNew && rowIdx >= 1 && rowIdx < data.length) {
      ws.getRange(rowIdx+1, 1, 1, 14).setValues([row]);
    } else {
      ws.appendRow(row);
      // Notification email à la direction pour tout nouveau post
      try {
        MailApp.sendEmail({
          to: "m.mokhtari@hecg.fr",
          subject: "[HECG Com] Nouveau post créé : " + refpost,
          htmlBody: "<h3 style='color:#1A4E8A'>Nouveau post créé dans le suivi Com</h3>" +
            "<table style='font-family:sans-serif;font-size:13px;border-collapse:collapse'>" +
            "<tr><td style='padding:4px 12px 4px 0;font-weight:700'>Référence</td><td>" + refpost + "</td></tr>" +
            "<tr><td style='padding:4px 12px 4px 0;font-weight:700'>Plateforme</td><td>" + String(p.plateforme||"—") + "</td></tr>" +
            "<tr><td style='padding:4px 12px 4px 0;font-weight:700'>Thème</td><td>" + String(p.theme||"—") + "</td></tr>" +
            "<tr><td style='padding:4px 12px 4px 0;font-weight:700'>Idée de contenu</td><td>" + String(p.ideeContenu||"—") + "</td></tr>" +
            "<tr><td style='padding:4px 12px 4px 0;font-weight:700'>Date prévisionnelle</td><td>" + String(p.datePrevue||"—") + "</td></tr>" +
            "<tr><td style='padding:4px 12px 4px 0;font-weight:700'>Date butoir direction</td><td>" + String(p.dateButoir||"—") + "</td></tr>" +
            "<tr><td style='padding:4px 12px 4px 0;font-weight:700'>Créé par</td><td>" + String(p.nomAuteur||p.idAuteur||"Inconnu") + "</td></tr>" +
            "</table>"
        });
      } catch(eNotif) { Logger.log("Erreur notif SPC : " + eNotif); }
    }
    return createJsonResponse_({ success: true });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleDeleteSuiviPostCom_(p, ss) {
  try {
    var ws = _getSuiviPostComSheet_(ss);
    var data = ws.getDataRange().getValues();
    var idStr = String(p.id||"");
    if (idStr.startsWith("SPC-")) {
      var rowIdx = parseInt(idStr.slice(4));
      if (rowIdx >= 1 && rowIdx < data.length) {
        ws.deleteRow(rowIdx+1); return createJsonResponse_({ success: true });
      }
    }
    return createJsonResponse_({ success: false, message: "Post introuvable." });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleAddSPCEchange_(p, ss) {
  try {
    var ws = _getSuiviPostComSheet_(ss);
    var data = ws.getDataRange().getValues();
    var idStr = String(p.id||"");
    if (!idStr.startsWith("SPC-")) return createJsonResponse_({ success: false, message: "ID invalide." });
    var rowIdx = parseInt(idStr.slice(4));
    if (rowIdx < 1 || rowIdx >= data.length) return createJsonResponse_({ success: false, message: "Post introuvable." });
    var carnet = _parseSPCJson_(data[rowIdx][12]);
    carnet.push({
      date:    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm"),
      auteur:  String(p.nomAuteur || p.idAuteur || "Inconnu"),
      message: String(p.message||"").trim()
    });
    ws.getRange(rowIdx+1, 13).setValue(JSON.stringify(carnet));
    return createJsonResponse_({ success: true, carnetEchanges: carnet });
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function _uploadVisualToFolder_(p, folderId) {
  var base64   = String(p.base64||"");
  var mimeType = String(p.mimeType||"image/jpeg");
  var filename = String(p.filename||"visuel.jpg");
  if (!base64) return createJsonResponse_({ success: false, message: "Aucune donnee recue." });
  var folder   = DriveApp.getFolderById(folderId);
  var blob     = Utilities.newBlob(Utilities.base64Decode(base64), mimeType, filename);
  var file     = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return createJsonResponse_({ success: true, fileId: file.getId(), filename: file.getName() });
}

function handleUploadSPCVisual_(p, ss) {
  try { return _uploadVisualToFolder_(p, "1qbOS58i09FIdNThwsHIxEdnrXsdK2icM"); }
  catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

function handleUploadMMOKVisual_(p, ss) {
  try {
    if (p.vieScRole !== "Super-admin")
      return createJsonResponse_({ success: false, message: "Acces Super-admin requis." });
    return _uploadVisualToFolder_(p, "1qbOS58i09FIdNThwsHIxEdnrXsdK2icM");
  } catch(e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}

// Le moteur de synchronisation Google Contacts est dans synchrocontacts.gs (fichier séparé).

// ==========================================
// ONE-SHOT — CORRECTION COEFFICIENTS BTS CG
// ==========================================
// Exécuter UNE SEULE FOIS depuis l'éditeur Apps Script pour corriger les coefficients BTS CG.
function corrigerCoefficientsBTSCG_() {
  const ss  = SpreadsheetApp.getActiveSpreadsheet();
  const ws  = ss.getSheetByName("Referentiel_matieres");
  if (!ws) { Logger.log("❌ Feuille 'Referentiel_matieres' introuvable."); return; }
  const data = ws.getDataRange().getValues();

  // Mapping pattern → nouveau coefficient (priorité décroissante — les patterns E5..E8 passent en premier)
  const FIXES = [
    { test: m => /^E5(\s|$|-)/i.test(m.trim()) || /^e5$/i.test(m.trim()), coeff: 9 },
    { test: m => /^E6(\s|$|-)/i.test(m.trim()) || /^e6$/i.test(m.trim()), coeff: 5 },
    { test: m => /^E7(\s|$|-)/i.test(m.trim()) || /^e7$/i.test(m.trim()), coeff: 5 },
    { test: m => /^E8(\s|$|-)/i.test(m.trim()) || /^e8$/i.test(m.trim()), coeff: 5 },
    // CEJM : sigle ou nom complet
    { test: m => /\bcejm\b/i.test(m) || /culture\s+.*(économique|juridique|managérial)/i.test(m), coeff: 6 },
    // CGE : sigle ou nom commençant par "Comptabilité"
    { test: m => /\bcge\b/i.test(m) || /^comptabilit/i.test(m.trim()), coeff: 4 },
    // Anglais / Langue vivante (avant Math pour éviter tout conflit)
    { test: m => /anglais/i.test(m) || /langue\s+vivante/i.test(m) || /\blv[12]\b/i.test(m), coeff: 3 },
    // Math / Statistiques
    { test: m => /math/i.test(m) || /statistique/i.test(m), coeff: 3 },
  ];

  let changed = 0;
  for (let i = 1; i < data.length; i++) {
    const dip = String(data[i][0] || "").trim().toUpperCase();
    if (dip !== 'BTS CG' && dip !== 'BTS') continue;
    const matiere = String(data[i][1] || "").trim();
    for (const fix of FIXES) {
      if (fix.test(matiere)) {
        const ancien = data[i][3];
        ws.getRange(i + 1, 4).setValue(fix.coeff);
        Logger.log(`✅ BTS CG — "${matiere}" : coeff ${ancien} → ${fix.coeff}`);
        changed++;
        break;
      }
    }
  }
  Logger.log(`Terminé : ${changed} coefficient(s) mis à jour.`);
}
