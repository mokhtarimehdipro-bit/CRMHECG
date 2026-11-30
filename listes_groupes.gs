// ════════════════════════════════════════════════════════════════════════════
//  LISTES DE DIFFUSION = GROUPES GOOGLE WORKSPACE (décision direction 2026-11-30)
//  Problème : une fiche Contacts « 📧 Liste HECG_Formateurs » contenant les adresses des personnes faisait
//  apparaître la liste dans Gmail dès qu'on tapait l'adresse d'une personne (ex. a.mhoudini@hecg.fr).
//  Solution : chaque libellé de diffusion pointe vers UNE adresse de groupe Workspace ; la fiche « Liste »
//  ne contient plus que cette adresse.
//    HECG_<classe>  → groupe étudiants de la classe (Pilotage Workspace : etu-<classe>@hecg.fr)
//    FORM-<classe>  → groupe formateurs de la classe (form-<classe>@hecg.fr, formateurs choisis dans Pilotage)
//    autres (HECG_Formateurs, HECG, HECG_AIX, classe non paramétrée) → groupe « liste-<libellé>@hecg.fr »
//  Chaque nuit (début de la synchro contacts de 2 h) : création des groupes manquants, ajout des membres
//  manquants, retrait des membres en trop (rôle « membre » seulement ; jamais de suppression de groupe).
//  La correspondance libellé → groupe n'est retenue que pour les groupes synchronisés sans erreur.
// ════════════════════════════════════════════════════════════════════════════
var LG_PROP = "PIL_LISTES_GROUPES";
var LG_DESC = "Liste de diffusion gérée par le CRM HECG";

function _lgCorrespondance_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty(LG_PROP) || "{}"); } catch (e) { return {}; }
}

// Membres attendus des groupes de classe, selon les règles et choix de Pilotage Workspace
function _lgClassesPilotage_(ss) {
  var formateurs = _pilFormateurs_(ss), fParId = {};
  formateurs.forEach(function (f) { fParId[f.id] = f; });
  return _pilClasses_(ss).filter(function (c) { return c.actif; }).map(function (c) {
    var form = (c.formateurs === null ? formateurs.filter(function (f) { return !f.sorti && f.classes.indexOf(c.classe) !== -1; }).map(function (f) { return f.id; }) : c.formateurs)
      .map(function (id) { return fParId[id] && /@hecg\.fr$/.test(fParId[id].email) ? fParId[id].email : ""; }).filter(Boolean);
    return { cle: sc2NormLabel(c.classe), classe: c.classe, etu: c.etu, form: c.form,
      etuMembres: c.etudiants.filter(function (e) { return e.email; }).map(function (e) { return e.email; }), formMembres: form };
  });
}

// Cibles : libellé → { groupe, nom, membres }
function _lgCibles_(ss) {
  var listes = sc2PersonnesCrm(ss, { adresses: true }).listes, classes = {}, cibles = {};
  _lgClassesPilotage_(ss).forEach(function (c) { classes[c.cle] = c; });
  listes.forEach(function (L) {
    var l = L.nom, m;
    if ((m = /^HECG_(.+)$/.exec(l)) && classes[m[1]]) cibles[l] = { groupe: classes[m[1]].etu, nom: "Étudiants " + classes[m[1]].classe, membres: classes[m[1]].etuMembres };
    else if ((m = /^FORM-(.+)$/.exec(l)) && classes[m[1]]) cibles[l] = { groupe: classes[m[1]].form, nom: "Formateurs " + classes[m[1]].classe, membres: classes[m[1]].formMembres };
    else cibles[l] = { groupe: "liste-" + _pilSlug_(l) + "@" + PIL_DOMAINE, nom: "Liste " + l, membres: L.emails, liste: true };
  });
  return cibles;
}

function _lgSyncGroupe_(c, res) {
  var existe = true;
  try { _wsFetch_("get", "/groups/" + encodeURIComponent(c.groupe)); } catch (e) { if (/\(404\)/.test(e.message)) existe = false; else throw e; }
  if (!existe) { _wsFetch_("post", "/groups", { email: c.groupe, name: c.nom, description: LG_DESC + (c.liste ? "" : " (groupe de classe)") }); res.crees.push(c.groupe); }
  var voulu = {}; c.membres.forEach(function (m) { voulu[String(m).toLowerCase()] = 1; });
  var actuels = existe ? _pilMembres_(c.groupe) : [], present = {};
  actuels.forEach(function (m) {
    present[m.email] = 1;
    if (!voulu[m.email] && m.role === "MEMBER" && m.type === "USER") { _wsFetch_("delete", "/groups/" + encodeURIComponent(c.groupe) + "/members/" + encodeURIComponent(m.email)); res.retraits++; }
  });
  Object.keys(voulu).forEach(function (m) {
    if (present[m]) return;
    try { _wsFetch_("post", "/groups/" + encodeURIComponent(c.groupe) + "/members", { email: m, role: "MEMBER" }); res.ajouts++; }
    catch (eA) { if (!/409|already exists|duplicate/i.test(eA.message)) res.erreurs.push(c.groupe + " ← " + m + " : " + eA.message); }
  });
}

// Synchronise tous les groupes des libellés ; enregistre la correspondance libellé → groupe.
function synchroGroupesListes_(ss, budgetMs) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var fin = Date.now() + (budgetMs || 240000), cibles = _lgCibles_(ss), ancien = _lgCorrespondance_(), map = {};
  var res = { crees: [], ajouts: 0, retraits: 0, erreurs: [], groupes: 0, restants: 0 };
  Object.keys(cibles).forEach(function (l) {
    if (Date.now() > fin) { res.restants++; if (ancien[l] === cibles[l].groupe) map[l] = ancien[l]; return; }
    try { _lgSyncGroupe_(cibles[l], res); map[l] = cibles[l].groupe; res.groupes++; }
    catch (e) { res.erreurs.push(l + " → " + cibles[l].groupe + " : " + e.message); }
  });
  PropertiesService.getScriptProperties().setProperty(LG_PROP, JSON.stringify(map));
  var txt = res.groupes + " groupe(s) de liste synchronisé(s), " + res.crees.length + " créé(s), " + res.ajouts + " membre(s) ajouté(s), " + res.retraits + " retiré(s)"
    + (res.restants ? ", " + res.restants + " reporté(s) (temps)" : "") + (res.erreurs.length ? " — " + res.erreurs.length + " erreur(s) : " + res.erreurs.slice(0, 5).join(" ; ") : "");
  Logger.log("📧 " + txt);
  try { logAction("Synchro nocturne", "", "Modification", "Contacts — listes de diffusion (groupes Workspace)", "Groupes", txt); } catch (eL) {}
  res.texte = txt; res.correspondance = map;
  return res;
}

// Éditeur : synchronisation immédiate (puis la synchro contacts réécrit les fiches « Liste » à 2 h,
// ou tout de suite avec remiseAPlatContactsSuite / listesDiffusionDemarrer).
function synchroGroupesListes() {
  var r = synchroGroupesListes_(SpreadsheetApp.getActiveSpreadsheet(), 300000);
  Logger.log(Object.keys(r.correspondance).sort().map(function (l) { return l + " → " + r.correspondance[l]; }).join("\n"));
}

// Éditeur, une fois : synchro des groupes de listes chaque nuit à 1 h (avant la synchro contacts de 2 h)
function installerSynchroGroupesListes() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === "synchroGroupesListes") ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger("synchroGroupesListes").timeBased().everyDays(1).atHour(1).inTimezone("Europe/Paris").create();
  Logger.log("✅ synchroGroupesListes programmé chaque jour à 1 h.");
}
