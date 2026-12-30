/* ═══════════ CONSOLE DES DROITS (Paramètres › Console avancée — compte maître uniquement, 18/12/2026) ═══════════
   Droits par membre × module / sous-module : « ecriture », « lecture » ou « aucun ». Sans réglage : comportement
   habituel (rôle CRM / rôle Vie scolaire). Un sous-module sans réglage hérite de son module.
   Contrôle côté serveur dans doPostInner_ (code.gs) : module déduit de l'action (table DROITS_ACTIONS), à défaut
   de la page d'origine (_page) ; action d'écriture repérée par son verbe (DROITS_RX_ECRITURE).
   Le compte maître n'est jamais limité. Feuille DROITS : Réf | Mail | Module | Niveau | Modifié le | Par. */

var DROITS_FEUILLE = "DROITS", DROITS_H = ["Réf", "Mail", "Module", "Niveau", "Modifié le", "Par"];
var DROITS_NIVEAUX = ["ecriture", "lecture", "aucun"];

var DROITS_MODULES = [
  { id: "etudiants", label: "Étudiants (liste et dossiers)" },
  { id: "entreprises", label: "Entreprises" },
  { id: "alertes", label: "Alertes" },
  { id: "offres", label: "Offres" },
  { id: "statistiques", label: "Statistiques" },
  { id: "communication", label: "Communication", subs: [
    { id: "communication.campagnes", label: "Campagnes e-mailing (et relance hebdo)" },
    { id: "communication.signature", label: "Signature HECG" },
    { id: "communication.posts", label: "Suivi des posts et événements" } ] },
  { id: "taches", label: "Tâches" },
  { id: "vie_scolaire", label: "Vie scolaire", subs: [
    { id: "vs.notes", label: "Notes examens" }, { id: "vs.delegues", label: "Délégués & PP" },
    { id: "vs.formateurs", label: "Personnel encadrant" }, { id: "vs.ged", label: "GED" },
    { id: "vs.qualiopi", label: "Qualiopi" }, { id: "vs.salles", label: "Salles & Simulations" },
    { id: "vs.suivis", label: "Tableaux de suivis Excel" }, { id: "vs.memoires", label: "Suivi des mémoires" },
    { id: "vs.frises", label: "Frises chronologiques" }, { id: "vs.rdv", label: "Suivi des RDV" },
    { id: "vs.examens", label: "Inscriptions examens" }, { id: "vs.pc", label: "Suivi des PC" },
    { id: "vs.maintenance", label: "Tickets maintenance" }, { id: "vs.formulaires", label: "Formulaires" },
    { id: "vs.planning", label: "Planning équipes" }, { id: "vs.inscription", label: "Inscriptions" },
    { id: "vs.mails", label: "Mails" }, { id: "vs.mmok", label: "MMOK" },
    { id: "vs.charlemagne", label: "Contrôle Charlemagne" }, { id: "vs.directeurs", label: "Comparatif directeurs" },
    { id: "vs.fp2", label: "Fiches de positionnement" }, { id: "vs.recruteurs", label: "Recruteurs & relances" } ] },
  { id: "pilotage", label: "Pilotage Workspace" },
  { id: "historique", label: "Historique" },
  { id: "cv", label: "CV HECG" },
  { id: "assistant", label: "Assistant IA" }
];

// Action → module (première règle qui correspond). Les actions « communes » ne sont jamais bloquées.
var DROITS_COMMUNES = /^(getMesDroits|getPresence|getMessagerie|logExport|getApparence|saveApparence|getTropheeData|saveTropheePrefs|markTropheesVus|getStudentsMinList|getEnterprisesMinList|getClassesList|getPersonnelList|getReferentielMatieres|getActivityStats|getMesFrises|toggleEtapeFrise|guideLu)$/;
var DROITS_ACTIONS = [
  [/^(getDashboardData|addStudent|updateStudent|changeStudentMdp|deleteStudent|getStudentDetails|getCarnetHistorique|addNote|getSuiviCandidatures|addSuiviCandidature|updateSuiviCandidature|deleteSuiviCandidature|addSuiviCandidatureNote|uploadCV|setStudentAlert|getAllStudentAlerts|completeStudentAlert|updateStudentAlert|cancelStudentAlert|comptesEtudiant|attachStudentToEnterprise|gedGetStudentDocs|gedLinkStudentFolder|gedUploadStudentDoc|uploadReleveNote|getReleveNotes|deleteReleveNote|itineraireCabinets)$/, "etudiants"],
  [/^(getPartners|getPartnerHistory|addPartner|addPartnerNote|setPartnerAlert|updateContact|deleteContact|updateEnterprise|deleteEnterprise|getArchives|restoreArchive|linkMAToStudents|confirmFormerAlternant|removeFormerAlternant|signalFormerAlternant|detachStudentFromEnterprise|mergePartners|checkPartnerDuplicate|getPartnerDetails|getPostesContacts|getCarteEntreprises|importCabinets|importInsee|recalerAdressesSirene|harmoniserAdresses|saveSiretEntreprise|completerSirets|reparerSirets|getProspects|deleteProspect|getSalonRef|addProspectsSalon|saveSalonEvenement)$/, "entreprises"],
  [/^(getAllAlerts|getAlertsHistory|completeAlert|updateAlert|cancelAlert|testAlert)$/, "alertes"],
  [/^(getOffres|addOffreNote|getOffreNotes|addOffre|updateOffre|bulkUpdateOffres|deleteOffre|partagerOffre|postulerOffre)$/, "offres"],
  [/^(getStats|getCubeData|exportCubeToSheet)$/, "statistiques"],
  [/^(getCampagnes|addCampagne|updateCampaign|deleteCampagne|duplicateCampaign|runCampagne|testCampaign|campagneFiltresOptions|getMailsLog|getMailDetail|sendRelanceHebdo|previewRelanceHebdo|sendOneRelance|getRelanceConfig|saveRelanceConfig|installRelanceTrigger|getTemplateRelance|saveTemplateRelance|testTemplateRelance|getSettings|saveSettings)$/, "communication.campagnes"],
  [/^signatureHecg$/, "communication.signature"],
  [/^(getComEvents|saveComEvent|deleteComEvent|previewComMail|sendComMail|getEvents|addEvent|getParticipants|markPresence|getSuiviPostCom|saveSuiviPostCom|deleteSuiviPostCom|uploadSPCVisual|addSPCEchange)$/, "communication.posts"],
  [/^(getMissions|updateMissionStatus|addMissionNote|aspirerMissionsNow|updateMissionField|addMission|getTaches|getTachesRef|saveTache|saveTachesParams|purgeTaches)$/, "taches"],
  [/^(getHistory|getBilanJournalier|getRapportHebdomadaire|getActiviteEtudiants)$/, "historique"],
  [/^(pilotage|workspaceComptes|auditLibelleContacts)$/, "pilotage"],
  [/^(getNotes|saveNote|deleteNote|updateResultatNote|getStatsNotes|getHistoriqueStatutNotes|saveNotesBulk|updateNotesClasse|getStatsExclusions|saveStatsExclusion|getStatsMatieres)$/, "vs.notes"],
  [/^(getClassesInfo|saveClasseInfo|razClasseInfo)$/, "vs.delegues"],
  [/^(getFormateurs|saveFormateur|deleteFormateur|getPersonnel|savePersonnel|deletePersonnel)$/, "vs.formateurs"],
  [/^(getPlanningTaches|savePlanningTache|deletePlanningTache|getRefTaches|saveRefTache|getObjectifsSemaine|saveObjectifSemaine|deleteObjectifSemaine|updateObjectifEtat|getObjectifsStats|getObjectifsStatsSemaines|getSyntheseSemaine|saveSyntheseSemaine|migratePlanningWeek)$/, "vs.planning"],
  [/^(previewInscriptions|aspirerInscriptions)$/, "vs.inscription"],
  [/^ged/, "vs.ged"],
  [/^(getQualiopiPreuves|saveQualiopiPreuve|deleteQualiopiPreuve|updateQualiopiPreuve|getQualiopiActions|saveQualiopiAction|uploadQualiopiFile|getQualiopiDossierUrl|getQuestionnaireQualiopiStats|getQuestionnaireQualiopiSuivi|getQuestionnaireLinks)$/, "vs.qualiopi"],
  [/^(getSalles|saveSalle|getSallePlan|saveSallePlan|deleteSalle|getSimulations|saveSimulation|deleteSimulation|exsim|getSuiviEXB|saveSuiviEXB|deleteSuiviEXB|createEXBBatch|createEXBBatchByTypo|uploadEXBFile|deleteEXBSession)$/, "vs.salles"],
  [/^(getMMOK|saveMMOK|deleteMMOK|uploadMMOKVisual)$/, "vs.mmok"],
  [/^(getTableauxSuivi|createTableauSuivi|masquerTableauSuivi|getSuiviImportOptions|previewSuiviImport|importSuiviData|syncTableauSuivi)$/, "vs.suivis"],
  [/^(getMemoires|saveMemoire|uploadMemoireDoc|archiveMemoireDoc|saveEchangeMemoire|saveMotsClesMemoire|getMemoiresChecklist|saveMemoiresChecklist)$/, "vs.memoires"],
  [/^(getFrises|saveFrise|dossierFrise)$/, "vs.frises"],
  [/^(controleCharlemagne|getControleCharlemagne)$/, "vs.charlemagne"],
  [/^(getRdv|saveRdv|statutRdv|saveReferentRdv|importerRdvCharlemagne|getRdvParams|saveRdvParams|previewMailsRdv|sendMailsRdv|getRdvAnalyse|harmoniserVisiteurs|importerRdvExcel|saveDrapeauRdv)$/, "vs.rdv"],
  [/^getComparatifDirecteurs$/, "vs.directeurs"],
  [/^(getExamens|saveExamen|uploadExamDoc|archiveExamDoc)$/, "vs.examens"],
  [/^(getPc|savePc|deletePc|savePcAnnee|importerPc|getPcInventaire|savePcInventaire)$/, "vs.pc"],
  [/^(getTicketsMaintenance|updateTicketMaintenance)$/, "vs.maintenance"],
  [/^(getFormulaires|saveFormulaire|deleteFormulaire|setFormulaireNotif|getFormulaireReponses)$/, "vs.formulaires"],
  [/^(getAuditRecruteurs|lancerAuditRecruteurs|saveMdpRecruteurs|getRelanceCandidatures|saveRelanceCandidatures)$/, "vs.recruteurs"],
  [/^(fpDecouverte|fpLireFiche|fpInventaire|fpEtudiants|fp2)$/, "vs.fp2"],
  [/^cv$/, "cv"],
  [/^assistant/, "assistant"]
];
var DROITS_PAGES = { "dashboard.html": "etudiants", "dossier.html": "etudiants", "partenaires.html": "entreprises", "dossier_partenaire.html": "entreprises",
  "prospects.html": "entreprises", "alertes.html": "alertes", "offres.html": "offres", "statistiques.html": "statistiques", "campagnes.html": "communication.campagnes",
  "campagne.html": "communication.campagnes", "communication.html": "communication.posts", "missions.html": "taches", "vie_scolaire.html": "vie_scolaire",
  "pilotage.html": "pilotage", "historique.html": "historique", "positionnement.html": "vs.fp2", "cv.html": "cv" };
var DROITS_RX_ECRITURE = /^(add|save|update|delete|set|create|import|bulk|send|run|duplicate|merge|link|confirm|remove|signal|detach|complete|cancel|mark|upload|archive|restore|change|toggle|raz|purge|lancer|aspirer|completer|reparer|harmoniser|recaler|statut|install|partager|masquer|sync|migrate|attach|appliquer|supprimer|suspendre|reactiver|ecrire|creer|modifier|enregistrer|ajouter|retirer|preparer|rapatrier|corriger|libelleAjuster|libelleAnnuler|libellesMaj|restaurer|reprendre|envoyer|valider|validation|versDossier|pdf)/i;

function _droitsParent_(mod) {
  if (mod.indexOf("vs.") === 0) return "vie_scolaire";
  var i = mod.indexOf("."); return i > 0 ? mod.slice(0, i) : "";
}
function _droitsModuleAction_(action, page) {
  if (DROITS_COMMUNES.test(action)) return "";
  for (var i = 0; i < DROITS_ACTIONS.length; i++) if (DROITS_ACTIONS[i][0].test(action)) return DROITS_ACTIONS[i][1];
  return DROITS_PAGES[String(page || "").split("?")[0]] || "";
}
function _droitsEstEcriture_(action, p) {
  if (DROITS_RX_ECRITURE.test(action)) return true;
  var op = String((p && (p.op || p.operation)) || "");
  return !!op && DROITS_RX_ECRITURE.test(op);
}
// Table complète { ref: { module: niveau } } (cache 5 min)
function _droitsTous_(ss) {
  var c = CacheService.getScriptCache(), v = c.get("droits_v1");
  if (v) { try { return JSON.parse(v); } catch (e) {} }
  var out = {}, ws = (ss || SpreadsheetApp.openById("1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ")).getSheetByName(DROITS_FEUILLE);
  if (ws && ws.getLastRow() > 1) ws.getRange(2, 1, ws.getLastRow() - 1, 4).getValues().forEach(function (r) {
    var ref = String(r[0] || "").trim(), mod = String(r[2] || "").trim(), niv = String(r[3] || "").trim().toLowerCase();
    if (ref && mod && DROITS_NIVEAUX.indexOf(niv) !== -1) (out[ref] = out[ref] || {})[mod] = niv;
  });
  try { c.put("droits_v1", JSON.stringify(out), 300); } catch (e) {}
  return out;
}
function _droitsDe_(ss, ref) { return _droitsTous_(ss)[String(ref || "").trim()] || {}; }
// Niveau effectif (sous-module → module) ; "" = pas de réglage (comportement habituel)
function _droitsNiveau_(droits, mod) {
  if (!mod) return "";
  if (droits[mod]) return droits[mod];
  var par = _droitsParent_(mod);
  return par && droits[par] ? droits[par] : "";
}
/** Contrôle d'une requête (appelé par doPostInner_). Renvoie "" si autorisé, sinon le motif du refus. */
function _droitsControle_(ss, session, action, p) {
  if (!session || session.role === "Etudiant") return "";
  if (PARAM_MASTER_EMAILS.indexOf(String(session.email || "").toLowerCase()) !== -1) return "";
  var droits = _droitsDe_(ss, session.ref);
  if (!Object.keys(droits).length) return "";
  var mod = _droitsModuleAction_(action, p && p._page);
  var niv = _droitsNiveau_(droits, mod);
  if (!niv || niv === "ecriture") return "";
  var lib = _droitsLibelle_(mod);
  if (niv === "aucun") return "vous n'avez pas accès au module « " + lib + " »";
  if (niv === "lecture" && _droitsEstEcriture_(action, p)) return "le module « " + lib + " » est en lecture seule pour vous";
  return "";
}
function _droitsLibelle_(mod) {
  var t = "";
  DROITS_MODULES.forEach(function (m) { if (m.id === mod) t = m.label; (m.subs || []).forEach(function (s) { if (s.id === mod) t = m.label + " › " + s.label; }); });
  return t || mod;
}

// ── API ──
function handleGetMesDroits_(p, ss) {
  var droits = _droitsDe_(ss, p.refAuteur);
  return createJsonResponse_({ success: true, droits: droits, maitre: PARAM_MASTER_EMAILS.indexOf(String(p.emailAuteur || "").toLowerCase()) !== -1, inde: _droitsInde_(p) });
}
function handleGetDroitsConsole_(p, ss) {
  if (!_paramIsMaster_(ss, p)) return createJsonResponse_({ success: false, message: "Réservé au compte maître." });
  return createJsonResponse_({ success: true, modules: DROITS_MODULES, droits: _droitsTous_(ss) });
}
function handleSaveDroitsMembre_(p, ss) {
  var sess = _paramIsMaster_(ss, p);
  if (!sess) return createJsonResponse_({ success: false, message: "Réservé au compte maître." });
  var ref = String(p.ref || "").trim(), nouveaux = p.droits || {};
  if (!ref) return createJsonResponse_({ success: false, message: "Membre manquant." });
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var P = _paramPersonnel_(ss), mail = "", qui = ref;
    for (var i = 1; i < P.data.length; i++) if (String(P.data[i][0]) === ref) { mail = String(P.data[i][6] || ""); qui = P.data[i][2] + " " + P.data[i][1]; }
    if (PARAM_MASTER_EMAILS.indexOf(mail.toLowerCase()) !== -1) return createJsonResponse_({ success: false, message: "Le compte maître a toujours tous les droits." });
    var ws = _pilFeuille_(ss, DROITS_FEUILLE, DROITS_H), avant = _droitsDe_(ss, ref), now = new Date(), changes = [];
    // On réécrit les lignes de ce membre : suppression puis ajout
    if (ws.getLastRow() > 1) {
      var d = ws.getRange(2, 1, ws.getLastRow() - 1, 1).getValues();
      for (var j = d.length - 1; j >= 0; j--) if (String(d[j][0]).trim() === ref) ws.deleteRow(j + 2);
    }
    var lignes = [];
    Object.keys(nouveaux).forEach(function (mod) {
      var niv = String(nouveaux[mod] || "").toLowerCase();
      if (DROITS_NIVEAUX.indexOf(niv) === -1) return;
      lignes.push([ref, mail, mod, niv, now, sess.nom || sess.email]);
    });
    if (lignes.length) ws.getRange(ws.getLastRow() + 1, 1, lignes.length, DROITS_H.length).setValues(lignes);
    var mods = {}; Object.keys(avant).concat(Object.keys(nouveaux)).forEach(function (m) { mods[m] = 1; });
    Object.keys(mods).forEach(function (m) {
      var a = avant[m] || "par défaut", n = DROITS_NIVEAUX.indexOf(String(nouveaux[m] || "").toLowerCase()) !== -1 ? String(nouveaux[m]).toLowerCase() : "par défaut";
      if (a !== n) changes.push(_droitsLibelle_(m) + " : " + a + " → " + n);
    });
    CacheService.getScriptCache().remove("droits_v1");
    if (changes.length) logAction_(sess.nom || sess.email, sess.role, "Modification", "Paramètres — Console des droits", ref, qui + " — " + changes.join(" | "));
    return createJsonResponse_({ success: true, changes: changes.length });
  } catch (e) { return createJsonResponse_({ success: false, message: String(e.message || e) }); }
  finally { try { lock.releaseLock(); } catch (eL) {} }
}
// Affiche le mot de passe d'un membre (compte maître ; consultation tracée dans l'Historique)
function handleGetMdpMembre_(p, ss) {
  var sess = _paramIsMaster_(ss, p);
  if (!sess) return createJsonResponse_({ success: false, message: "Réservé au compte maître." });
  var P = _paramPersonnel_(ss);
  for (var i = 1; i < P.data.length; i++) if (String(P.data[i][0]) === String(p.ref)) {
    logAction_(sess.nom || sess.email, sess.role, "Consultation", "Paramètres — Console des droits", String(p.ref), "Mot de passe affiché pour " + P.data[i][2] + " " + P.data[i][1]);
    return createJsonResponse_({ success: true, mdp: String(P.data[i][4] || ""), identifiants: [String(P.data[i][0] || ""), String(P.data[i][6] || "")].filter(Boolean) });
  }
  return createJsonResponse_({ success: false, message: "Membre introuvable." });
}
// Onglet « Objectifs » et saisies du pilotage : ouverts ou non à ce membre (inde.gs)
function _droitsInde_(p) { try { return p.roleAuteurValide === "Etudiant" ? { obj: false, saisie: false } : _indeOuvertPour_(p.refAuteur); } catch (e) { return { obj: false, saisie: false }; } }
