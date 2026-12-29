// ════════════════════════════════════════════════════════════════════════════
//  COMPTES WORKSPACE DES ÉTUDIANTS SORTIS (compte maître uniquement)
//  Rapprochement CRM (onglet ETUDIANTS, typologie « SORTI… ») ↔ annuaire Google Workspace :
//  1) par l'adresse @hecg.fr de la fiche (colonne AA) — sûr ; 2) à défaut par le nom, si un seul compte
//  étudiant porte ce nom — à vérifier. Un compte relié AUSSI à une fiche inscrite / préinscrite est bloqué.
//  Actions : suspendre (réversible, + déplacement dans l'unité « Anciens étudiants »), réactiver,
//  supprimer (définitif, uniquement un compte déjà suspendu). Tout est journalisé (WORKSPACE_ACTIONS + mouchard).
//  Droits utilisés : admin.directory.user et admin.directory.orgunit du compte du CRM (administrateur).
// ════════════════════════════════════════════════════════════════════════════
var WS_OU_ANCIENS = "/Anciens étudiants", WS_OU_ANCIENS_ADULTES = "/Anciens formateurs";
// Mise à jour 2026-11-30 (demande direction) : formateurs / encadrants sortis (feuille Adultes, col. K = date de sortie)
// ajoutés ; un compte SANS unité (racine « / ») ou hors des unités étudiantes n'est plus bloqué. Restent bloqués :
// administrateurs, comptes de la direction synchronisés, comptes reliés à une fiche ACTIVE (étudiant inscrit /
// préinscrit ou adulte non sorti), homonymes. Un rapprochement par le nom seul est signalé « à vérifier » et
// n'est jamais coché par les sélections groupées. Suppression possible directement (récupérable 20 jours).
var WS_ACT_HEADERS = ["Date", "Compte", "Nom", "Action", "Unité avant", "Unité après", "Fiche CRM", "Par", "Résultat"];
var WS_API = "https://admin.googleapis.com/admin/directory/v1";

function _wsFetch_(methode, chemin, corps) {
  var o = { method: methode, headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() }, muteHttpExceptions: true };
  if (corps) { o.contentType = "application/json"; o.payload = JSON.stringify(corps); }
  var r = UrlFetchApp.fetch(WS_API + chemin, o), c = r.getResponseCode();
  if (c >= 300) throw new Error("Google Workspace (" + c + ") : " + (function () { try { return JSON.parse(r.getContentText()).error.message; } catch (e) { return r.getContentText().slice(0, 200); } })());
  return r.getContentText() ? JSON.parse(r.getContentText()) : {};
}
function _wsComptes_() {
  var out = [], page = "";
  do {
    var j = _wsFetch_("get", "/users?customer=my_customer&maxResults=500&projection=basic&orderBy=email" + (page ? "&pageToken=" + page : ""));
    (j.users || []).forEach(function (u) {
      out.push({ email: String(u.primaryEmail).toLowerCase(), nom: (u.name && u.name.fullName) || "", prenomWs: (u.name && u.name.givenName) || "", nomWs: (u.name && u.name.familyName) || "",
        ou: u.orgUnitPath || "/", suspendu: !!u.suspended, admin: !!u.isAdmin, derniere: u.lastLoginTime && !/^1970/.test(u.lastLoginTime) ? String(u.lastLoginTime).slice(0, 10) : "",
        alias: (u.aliases || []).map(function (a) { return String(a).toLowerCase(); }) });
    });
    page = j.nextPageToken || "";
  } while (page);
  return out;
}
function _wsEstEtudiantOu_(ou) { return /etudiant|étudiant|anciens/i.test(String(ou || "")); }
function _wsJournal_(ss, lignes) {
  if (!lignes.length) return;
  var ws = _vsxSheet_(ss, "WORKSPACE_ACTIONS", WS_ACT_HEADERS);
  ws.getRange(ws.getLastRow() + 1, 1, lignes.length, WS_ACT_HEADERS.length).setValues(lignes);
}
function _wsOuAnciens_(chemin) {
  chemin = chemin || WS_OU_ANCIENS;
  try { _wsFetch_("get", "/customer/my_customer/orgunits" + encodeURI(chemin).replace(/^\/?/, "/")); return; } catch (e) {}
  _wsFetch_("post", "/customer/my_customer/orgunits", { name: chemin.replace(/^\//, ""), parentOrgUnitPath: "/", description: "Comptes suspendus des " + (chemin === WS_OU_ANCIENS ? "étudiants" : "formateurs / encadrants") + " sortis (CRM HECG)" });
}
// Feuille Adultes : A=ID B=Nom C=Prénom D=Mail perso E=Mail pro K=Date de sortie M=Formateur (OUI/NON)
function _wsAdultes_(ss) {
  var ws; try { ws = getSheetSafe_(ss, "Adultes"); } catch (e) { try { ws = getSheetSafe_(ss, "FORMATEURS"); } catch (e2) { return []; } }
  var d = ws.getDataRange().getValues(), out = [];
  for (var i = 1; i < d.length; i++) {
    if (!d[i][0]) continue;
    var ks = d[i][10], sorti = ks instanceof Date ? !isNaN(ks.getTime()) : String(ks || "").trim() !== "";
    out.push({ id: String(d[i][0]).trim(), nom: String(d[i][1] || "").trim(), prenom: String(d[i][2] || "").trim(), sorti: sorti,
      dateSortie: ks instanceof Date && !isNaN(ks.getTime()) ? Utilities.formatDate(ks, "Europe/Paris", "dd/MM/yyyy") : String(ks || "").trim(),
      formateur: String(d[i][12] || "").trim().toUpperCase() === "OUI",
      mails: [d[i][4], d[i][3]].map(function (m) { return String(m || "").trim().toLowerCase(); }).filter(function (m) { return /@hecg\.fr$/.test(m); }) });
  }
  return out;
}

function _wsApercu_(ss) {
  var comptes = _wsComptes_(), parMail = {}, parNom = {};
  var proteges = {}; ((typeof SC2_TARGET_USERS !== "undefined" ? SC2_TARGET_USERS : []).concat(PIL_ADMINS)).forEach(function (m) { proteges[String(m).toLowerCase()] = 1; });
  comptes.forEach(function (c) {
    parMail[c.email] = c; c.alias.forEach(function (a) { parMail[a] = c; });
    if (c.admin) return;
    [_vsuNorm_(c.prenomWs + " " + c.nomWs), _vsuNorm_(c.nomWs + " " + c.prenomWs), _vsuNorm_(c.nom)].forEach(function (k) { if (k) { parNom[k] = parNom[k] || []; if (parNom[k].indexOf(c) === -1) parNom[k].push(c); } });
  });
  var etus = _vsuEtudiants_(ss), adultes = _wsAdultes_(ss), actifs = {}, vus = {};
  var lier = function (mails, prenom, nom, lib) {   // comptes reliés à une fiche ACTIVE : jamais touchés
    var trouve = false;
    mails.forEach(function (m) { if (m && parMail[m]) { actifs[parMail[m].email] = actifs[parMail[m].email] || lib; trouve = true; } });
    if (trouve) return;
    var l = parNom[_vsuNorm_(prenom + " " + nom)] || [];
    if (l.length === 1 && !actifs[l[0].email]) actifs[l[0].email] = lib + ", même nom";
  };
  etus.forEach(function (e) { if (e.inscrit) lier([e.mailHecg], e.prenom, e.nom, "étudiant " + e.prenom + " " + e.nom + " (" + e.typo + ")"); });
  adultes.forEach(function (a) { if (!a.sorti) lier(a.mails, a.prenom, a.nom, (a.formateur ? "formateur " : "encadrant ") + a.prenom + " " + a.nom + " (non sorti)"); });

  var sortis = [];
  etus.forEach(function (e) { if (/^sorti/i.test(e.typo)) sortis.push({ type: "Étudiant", id: e.id, prenom: e.prenom, nom: e.nom, mails: e.mailHecg ? [e.mailHecg] : [], typo: e.typo, classe: e.classe }); });
  adultes.forEach(function (a) { if (a.sorti) sortis.push({ type: a.formateur ? "Formateur" : "Encadrant", id: a.id, prenom: a.prenom, nom: a.nom, mails: a.mails, typo: "sorti" + (a.dateSortie ? " le " + a.dateSortie : ""), classe: "" }); });

  var items = [];
  sortis.forEach(function (e) {
    var c = null, rappr = "", doute = "";
    e.mails.some(function (m) { if (parMail[m]) { c = parMail[m]; rappr = "adresse"; return true; } return false; });
    if (!c) {
      var l = parNom[_vsuNorm_(e.prenom + " " + e.nom)] || [];
      if (l.length === 1) { c = l[0]; rappr = "nom"; doute = "rapproché par le nom seulement — à vérifier" + (e.mails.length ? " (l'adresse de la fiche, " + e.mails.join(", ") + ", n'existe pas dans Workspace)" : ""); }
      else if (l.length > 1) { items.push({ email: "", type: e.type, etuId: e.id, nomCrm: e.prenom + " " + e.nom, typo: e.typo, classe: e.classe, rappr: "homonymes", doute: l.length + " comptes portent ce nom : " + l.map(function (x) { return x.email; }).join(", "), bloque: true }); return; }
    }
    if (!c || c.admin) return;   // pas de compte Workspace (ou administrateur) : rien à faire
    var it = vus[c.email];
    if (it) { it.fiches.push(e.id); return; }   // plusieurs fiches sorties pour le même compte
    it = vus[c.email] = { email: c.email, type: e.type, nomWs: c.nom, ou: c.ou, sansUnite: c.ou === "/", suspendu: c.suspendu, derniere: c.derniere, etuId: e.id, fiches: [e.id],
      nomCrm: e.prenom + " " + e.nom, typo: e.typo, classe: e.classe, rappr: rappr, doute: doute, verif: rappr === "nom", bloque: false };
    if (proteges[c.email]) { it.bloque = true; it.doute = "compte de la direction / synchronisé : jamais traité ici"; }
    else if (actifs[c.email]) { it.bloque = true; it.doute = "compte aussi relié à une fiche ACTIVE : " + actifs[c.email]; }
    items.push(it);
  });
  // comptes étudiants actifs sans aucune fiche dans le CRM (information)
  var connus = {}; etus.forEach(function (e) { if (e.mailHecg) connus[e.mailHecg] = 1; connus["n:" + _vsuNorm_(e.prenom + " " + e.nom)] = 1; });
  var orphelins = comptes.filter(function (c) { return _wsEstEtudiantOu_(c.ou) && c.ou !== WS_OU_ANCIENS && !c.suspendu && !c.admin && !connus[c.email]
    && !connus["n:" + _vsuNorm_(c.prenomWs + " " + c.nomWs)] && !connus["n:" + _vsuNorm_(c.nom)]; })
    .map(function (c) { return { email: c.email, nomWs: c.nom, ou: c.ou, derniere: c.derniere }; });
  return { items: items, orphelins: orphelins, total: comptes.length };
}

function handleWorkspaceComptes_(p, ss) {
  if (!_fp2Autorise_(p) && !_pilAutorise_(p)) return createJsonResponse_({ success: false, message: "Module réservé à m.mokhtari@hecg.fr et a.mhoudini@hecg.fr." });
  var par = String(p.nomAuteur || p.emailAuteur || ""), op = String(p.op || "");
  try {
    if (op === "apercu") {
      var A = _wsApercu_(ss);
      logAction_(par, p.roleAuteur || "", "Consultation", "Comptes Workspace — étudiants sortis", "annuaire",
        "Rapprochement : " + A.items.length + " sorti(s) avec compte (" + A.items.filter(function (x) { return x.type !== "Étudiant"; }).length + " formateur(s)/encadrant(s), " + A.items.filter(function (x) { return x.sansUnite; }).length + " sans unité ; " + A.items.filter(function (x) { return !x.bloque && !x.suspendu; }).length + " actif(s) traitable(s)), " + A.orphelins.length + " compte(s) étudiant(s) sans fiche CRM");
      return createJsonResponse_({ success: true, items: A.items, orphelins: A.orphelins, total: A.total, ouAnciens: WS_OU_ANCIENS, ouAnciensAdultes: WS_OU_ANCIENS_ADULTES });
    }
    if (op === "suspendre" || op === "reactiver" || op === "supprimer") {
      var emails = (p.emails || []).map(function (x) { return String(x).trim().toLowerCase(); }).filter(Boolean).slice(0, 15);
      if (op === "supprimer" && String(p.confirmation || "") !== "SUPPRIMER") return createJsonResponse_({ success: false, message: "Confirmation manquante." });
      // garde-fou : on revérifie le rapprochement côté serveur (jamais un compte bloqué, jamais un compte hors liste)
      var A2 = _wsApercu_(ss), ok = {}; A2.items.forEach(function (x) { if (x.email && !x.bloque) ok[x.email] = x; });
      if (op === "reactiver") A2.items.forEach(function (x) { if (x.email) ok[x.email] = x; });
      var ouPour = function (x) { return x.type && x.type !== "Étudiant" ? WS_OU_ANCIENS_ADULTES : WS_OU_ANCIENS; }, ouFaites = {};
      var res = [], lignes = [];
      emails.forEach(function (em) {
        var x = ok[em];
        if (!x) { res.push({ email: em, statut: "refusé", detail: "compte non relié à une fiche sortie (ou bloqué)" }); return; }
        try {
          var u = _wsFetch_("get", "/users/" + encodeURIComponent(em) + "?projection=basic"), avant = u.orgUnitPath || "/", apres = avant;
          if (op === "suspendre") {
            var corps = { suspended: true };
            if (p.deplacer !== false) { var ouC = ouPour(x); if (!ouFaites[ouC]) { _wsOuAnciens_(ouC); ouFaites[ouC] = 1; } corps.orgUnitPath = ouC; apres = ouC; }
            _wsFetch_("put", "/users/" + encodeURIComponent(em), corps);
            res.push({ email: em, statut: "ok", detail: "suspendu" + (apres !== avant ? " · déplacé dans " + apres : "") });
          } else if (op === "reactiver") {
            // retour dans l'unité d'origine (dernière suspension journalisée)
            var wsJ = ss.getSheetByName("WORKSPACE_ACTIONS"), orig = "";
            if (wsJ && wsJ.getLastRow() > 1) { var dJ = wsJ.getRange(2, 1, wsJ.getLastRow() - 1, 9).getValues(); for (var k = dJ.length - 1; k >= 0; k--) if (String(dJ[k][1]).toLowerCase() === em && dJ[k][3] === "Suspension") { orig = String(dJ[k][4] || ""); break; } }
            var c2 = { suspended: false }; if (orig && orig !== avant) { c2.orgUnitPath = orig; apres = orig; }
            _wsFetch_("put", "/users/" + encodeURIComponent(em), c2);
            res.push({ email: em, statut: "ok", detail: "réactivé" + (apres !== avant ? " · remis dans " + apres : "") });
          } else {
            // suppression directe autorisée (demande direction 2026-11-30), y compris d'un compte actif ou sans unité
            _wsFetch_("delete", "/users/" + encodeURIComponent(em));
            apres = "(supprimé — récupérable 20 jours dans la console d'administration)";
            res.push({ email: em, statut: "ok", detail: "supprimé" });
          }
          lignes.push([new Date(), em, x.nomCrm || x.nomWs || "", op === "suspendre" ? "Suspension" : op === "reactiver" ? "Réactivation" : "Suppression", avant, apres, (x.fiches || [x.etuId]).join(", "), par, "OK"]);
        } catch (eU) { res.push({ email: em, statut: "erreur", detail: String(eU.message || eU).slice(0, 200) }); lignes.push([new Date(), em, x.nomCrm || "", op, "", "", x.etuId || "", par, "ÉCHEC : " + String(eU.message || eU).slice(0, 200)]); }
      });
      _wsJournal_(ss, lignes);
      logAction_(par, p.roleAuteur || "", op === "supprimer" ? "Suppression" : "Modification", "Comptes Workspace — étudiants / formateurs sortis", res.length + " compte(s)",
        ({ suspendre: "Suspension", reactiver: "Réactivation", supprimer: "SUPPRESSION DÉFINITIVE" })[op] + " — " + res.map(function (r) { return r.email + " : " + r.statut + (r.statut === "ok" ? " (" + r.detail + ")" : " (" + r.detail + ")"); }).join(" ; "));
      return createJsonResponse_({ success: true, resultats: res });
    }
    return createJsonResponse_({ success: false, message: "Opération inconnue : " + op });
  } catch (e) { return createJsonResponse_({ success: false, message: e.toString() }); }
}
// À lancer UNE fois dans l'éditeur : autorise la gestion des comptes et des unités (droits admin.directory.user / orgunit)
function autoriserGestionComptesWorkspace() { Logger.log(_wsComptes_().length + " comptes lus ; unités : " + (_wsFetch_("get", "/customer/my_customer/orgunits?type=all").organizationUnits || []).length); }

// ════════════════════════════════════════════════════════════════════════════
//  ADRESSES @hecg.fr DES ÉTUDIANTS (colonne AA « Mail HECG ») — demande direction 2026-11-30
//  Complète / corrige la colonne AA depuis l'annuaire Workspace :
//   1) AA vide, invalide, hors domaine ou inexistante dans Workspace ;
//   2) source : adresse @hecg.fr présente dans la colonne E (mail perso), sinon compte Workspace
//      UNIQUE portant le même nom (hors comptes des adultes / de la direction, hors compte déjà pris par une autre fiche).
//  Une adresse perso trouvée en AA est déplacée en E si E est vide ou ne contient qu'une @hecg.fr.
//  Avant / après journalisés dans la feuille MAJ_MAILS_HECG + mouchard.
// ════════════════════════════════════════════════════════════════════════════
var WS_MAJ_MAILS_H = ["Date", "Par", "ID", "Étudiant", "Typologie", "Mail HECG avant", "Mail HECG après", "Mail perso avant", "Mail perso après", "Méthode"];
function _wsMailsEtudiants_(ss, appliquer, par) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var comptes = _wsComptes_(), parMail = {}, parNom = {}, exclus = {};
  ((typeof SC2_TARGET_USERS !== "undefined" ? SC2_TARGET_USERS : []).concat(PIL_ADMINS)).forEach(function (m) { exclus[String(m).toLowerCase()] = 1; });
  _wsAdultes_(ss).forEach(function (a) { a.mails.forEach(function (m) { exclus[m] = 1; }); });
  comptes.forEach(function (c) {
    parMail[c.email] = c; c.alias.forEach(function (a) { parMail[a] = c; });
    if (c.admin || exclus[c.email]) return;
    [_vsuNorm_(c.prenomWs + " " + c.nomWs), _vsuNorm_(c.nomWs + " " + c.prenomWs), _vsuNorm_(c.nom)].forEach(function (k) { if (k) { parNom[k] = parNom[k] || []; if (parNom[k].indexOf(c) === -1) parNom[k].push(c); } });
  });
  var ws = getSheetSafe_(ss, "ETUDIANTS"), d = ws.getDataRange().getValues(), pris = {};
  for (var i = 1; i < d.length; i++) { var a0 = String(d[i][26] || "").trim().toLowerCase(); if (a0 && parMail[a0]) pris[parMail[a0].email] = String(d[i][0]).trim(); }
  var props = [], sansCompte = [], homonymes = [];
  for (var r = 1; r < d.length; r++) {
    var id = String(d[r][0] || "").trim(); if (!id || id.toUpperCase() === "ETU000X") continue;
    var nom = String(d[r][2] || "").trim(), prenom = String(d[r][3] || "").trim(), typo = String(d[r][20] || "").trim();
    var aa = String(d[r][26] || "").trim(), aaL = aa.toLowerCase(), perso = String(d[r][4] || "").trim(), persoL = perso.toLowerCase();
    var aaOk = /@hecg\.fr$/.test(aaL) && !!parMail[aaL];
    var persoHecg = /@hecg\.fr$/.test(persoL);
    if (aaOk) continue;   // colonne E jamais vidée (d'autres modules l'utilisent) ; les fiches Contacts ignorent déjà les @hecg.fr
    var cand = null, how = "";
    if (persoHecg && parMail[persoL]) { cand = parMail[persoL]; how = "adresse @hecg.fr trouvée dans la colonne Mail perso"; }
    else {
      var l = (parNom[_vsuNorm_(prenom + " " + nom)] || []).filter(function (c) { return !pris[c.email] || pris[c.email] === id; });
      if (l.length === 1) { cand = l[0]; how = "compte Workspace au même nom"; }
      else if (l.length > 1) { homonymes.push(prenom + " " + nom + " (" + id + ") : " + l.map(function (c) { return c.email; }).join(", ")); continue; }
    }
    if (!cand) { if (/inscrit/i.test(typo)) sansCompte.push(prenom + " " + nom + " (" + id + ", " + typo + ")" + (aa ? " — Mail HECG actuel : " + aa : "")); continue; }
    if (pris[cand.email] && pris[cand.email] !== id) { homonymes.push(prenom + " " + nom + " (" + id + ") : " + cand.email + " déjà sur la fiche " + pris[cand.email]); continue; }
    var nvPerso = perso;
    if (aa && !/@hecg\.fr$/.test(aaL) && (!nvPerso || persoHecg || nvPerso.toLowerCase() === aaL)) nvPerso = aa;   // adresse perso saisie dans « Mail HECG » → colonne E   // adresse perso saisie dans « Mail HECG »
    props.push({ ligne: r + 1, id: id, nom: prenom + " " + nom, typo: typo, avant: aa, apres: cand.email, persoAvant: perso, persoApres: nvPerso, methode: how });
    pris[cand.email] = id;
  }
  if (appliquer && props.length) {
    var jr = _vsxSheet_(ss, "MAJ_MAILS_HECG", WS_MAJ_MAILS_H), now = new Date();
    props.forEach(function (p) {
      ws.getRange(p.ligne, 27).setValue(p.apres);
      if (p.persoApres !== p.persoAvant) ws.getRange(p.ligne, 5).setValue(p.persoApres);
      try { _invalidateStudentDetailsCache_(p.id); } catch (e) {}
    });
    jr.getRange(jr.getLastRow() + 1, 1, props.length, WS_MAJ_MAILS_H.length).setValues(props.map(function (p) { return [now, par || "", p.id, p.nom, p.typo, p.avant, p.apres, p.persoAvant, p.persoApres, p.methode]; }));
    try { bumpDataVersion_(); } catch (e) {}
    try { _invalidateStudentAlertsCache_(); } catch (e) {}
    logAction_(par || "Direction", "", "Modification", "Étudiants — adresses @hecg.fr", props.length + " fiche(s)", "Colonne Mail HECG complétée/corrigée depuis l'annuaire Workspace (avant/après : feuille MAJ_MAILS_HECG) — "
      + props.slice(0, 40).map(function (p) { return p.id + " " + (p.avant || "∅") + " → " + p.apres; }).join(" ; "));
  }
  return { props: props, sansCompte: sansCompte, homonymes: homonymes };
}
function _wsMailsLog_(R, titre) {
  var nl = String.fromCharCode(10);
  Logger.log(titre + " : " + R.props.length + " fiche(s)" + nl + R.props.map(function (p) { return p.id + " | " + p.nom + " | " + p.typo + " | " + (p.avant || "∅") + " → " + p.apres + (p.persoApres !== p.persoAvant ? " | perso : " + (p.persoAvant || "∅") + " → " + (p.persoApres || "∅") : "") + " | " + p.methode; }).join(nl));
  Logger.log("Inscrits / préinscrits sans compte Workspace trouvé (" + R.sansCompte.length + ") :" + nl + R.sansCompte.join(nl));
  Logger.log("Cas ambigus non traités (" + R.homonymes.length + ") :" + nl + R.homonymes.join(nl));
}
function apercuMailsHecgEtudiants_() { _wsMailsLog_(_wsMailsEtudiants_(null, false), "APERÇU (rien n'est modifié)"); }
function corrigerMailsHecgEtudiants_() { _wsMailsLog_(_wsMailsEtudiants_(null, true, "Direction (éditeur)"), "CORRIGÉ"); }
