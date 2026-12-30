// =============================================================================
// TABLEAU DE PILOTAGE (projet en bêta) — suivi des portefeuilles de l'équipe
//  Axe 1 : étudiants par classe (admission, suivi mensuel, visites, CV)
//  Axe 2 : entreprises et lycées par secteur géographique (codes postaux)
//
//  BÊTA : INDE_ACTIF = false → seul le compte maître accède au module, AUCUN mail ne part vers
//  l'équipe, aucune règle du CRM n'est modifiée. Le passage à true est le « go » du projet.
//  Les données du module sont dans un classeur séparé et privé (propriété INDE_SS).
//  Actions : getInde (lecture) et inde (écriture), avec « op ».
// =============================================================================
var INDE_ACTIF = false;
var INDE_MAITRE = "m.mokhtari@hecg.fr";
var INDE_CRM = "1TfghkrbVnei_vQTdO3_jXW6-gqVQIKKYGtQN4_W_iWQ";
var INDE_URL = "https://mokhtarimehdipro-bit.github.io/CRMHECG/";
var INDE_FEUILLES = {
  CONFIG: ["Clé", "Valeur", "Mis à jour le", "Par"],
  SUIVI: ["ID étudiant", "Données", "Mis à jour le", "Par"],
  ETAT: ["ID étudiant", "Situation", "ID entreprise", "Entreprise", "Actif", "Entré le", "Situation depuis"],
  MOUVEMENTS: ["Date", "ID étudiant", "Étudiant", "Classe", "Type", "Avant", "Après", "ID entreprise", "Responsable", "Mail"],
  CREATIONS: ["ID contact", "ID entreprise", "Nouvelle entreprise", "Date", "Réf auteur", "Auteur"],
  LYCEES: ["UAI", "Fiche", "Suivi", "Mis à jour le", "Par"],
  HISTO: ["Date", "Mesures"],
  JOURNAL: ["Date", "Par", "Opération", "Détail"]
};
var INDE_COMMUNES = {"13080":"Aix-en-Provence","13090":"Aix-en-Provence","13100":"Aix-en-Provence, Le Tholonet, Saint-Marc-Jaumegarde, Beaurecueil, Saint-Antonin-sur-Bayon","13103":"Saint-Étienne-du-Grès, Mas-Blanc-des-Alpilles","13104":"Arles","13105":"Mimet","13109":"Simiane-Collongue","13110":"Port-de-Bouc","13111":"Coudoux","13112":"La Destrousse","13113":"Lamanon","13114":"Puyloubier","13115":"Saint-Paul-lès-Durance","13116":"Vernègues","13117":"Martigues","13118":"Istres","13119":"Saint-Savournin","13120":"Gardanne","13121":"Aurons","13122":"Ventabren","13123":"Arles","13124":"Peypin","13126":"Vauvenargues","13127":"Vitrolles","13129":"Arles","13130":"Berre-l'Étang","13140":"Miramas","13150":"Tarascon, Boulbon, Saint-Pierre-de-Mézoargues","13160":"Châteaurenard","13170":"Les Pennes-Mirabeau","13180":"Gignac-la-Nerthe","13190":"Allauch","13200":"Arles","13210":"Saint-Rémy-de-Provence","13220":"Châteauneuf-les-Martigues","13230":"Port-Saint-Louis-du-Rhône","13240":"Septèmes-les-Vallons","13250":"Saint-Chamas, Cornillon-Confoux","13260":"Cassis","13270":"Fos-sur-Mer","13280":"Arles","13290":"Aix-en-Provence","13300":"Salon-de-Provence","13310":"Saint-Martin-de-Crau","13320":"Bouc-Bel-Air","13330":"Pélissanne, La Barben","13340":"Rognac","13350":"Charleval","13360":"Roquevaire","13370":"Mallemort","13380":"Plan-de-Cuques","13390":"Auriol","13400":"Aubagne","13410":"Lambesc","13420":"Gémenos","13430":"Eyguières","13440":"Cabannes","13450":"Grans","13460":"Saintes-Maries-de-la-Mer","13470":"Carnoux-en-Provence","13480":"Cabriès","13490":"Jouques","13500":"Martigues","13510":"Éguilles","13520":"Maussane-les-Alpilles, Paradou, Les Baux-de-Provence","13530":"Trets","13540":"Aix-en-Provence","13550":"Noves","13560":"Sénas","13570":"Barbentane","13580":"La Fare-les-Oliviers","13590":"Meyreuil","13600":"La Ciotat, Ceyreste","13610":"Le Puy-Sainte-Réparade, Saint-Estève-Janson","13620":"Carry-le-Rouet","13630":"Eyragues","13640":"La Roque-d'Anthéron","13650":"Meyrargues","13660":"Orgon","13670":"Saint-Andiol, Verquières","13680":"Lançon-Provence","13690":"Graveson","13700":"Marignane","13710":"Fuveau","13720":"La Bouilladisse, Belcodène","13730":"Saint-Victoret","13740":"Le Rove","13750":"Plan-d'Orgon","13760":"Saint-Cannat","13770":"Venelles","13780":"Cuges-les-Pins","13790":"Rousset, Peynier, Châteauneuf-le-Rouge","13800":"Istres","13810":"Eygalières","13820":"Ensuès-la-Redonne","13821":"La Penne-sur-Huveaune","13830":"Roquefort-la-Bédoule","13840":"Rognes","13850":"Gréasque","13860":"Peyrolles-en-Provence","13870":"Rognonas","13880":"Velaux","13890":"Mouriès","13910":"Maillane","13920":"Saint-Mitre-les-Remparts","13930":"Aureille","13940":"Mollégès","13950":"Cadolive","13960":"Sausset-les-Pins","13980":"Alleins","13990":"Fontvieille","84120":"Pertuis, Mirabeau, Beaumont-de-Pertuis","84160":"Cadenet","84240":"La Tour-d'Aigues, La Bastide-des-Jourdans, Grambois, Ansouis","84360":"Lauris","84530":"Villelaure"};

// ── Outils ──────────────────────────────────────────────────────────────────
function _indeN_(s) { return String(s == null ? "" : s).normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase().replace(/[^a-z0-9]+/g, " ").trim(); }
function _indeJour_(v) {
  if (v instanceof Date) return isNaN(v.getTime()) ? "" : Utilities.formatDate(v, "Europe/Paris", "yyyy-MM-dd");
  var s = String(v == null ? "" : v).trim(), m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return m[0];
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  return m ? m[3] + "-" + ("0" + m[2]).slice(-2) + "-" + ("0" + m[1]).slice(-2) : "";
}
function _indeAuj_() { return Utilities.formatDate(new Date(), "Europe/Paris", "yyyy-MM-dd"); }
function _indePlus_(iso, n) { var d = new Date(iso + "T12:00:00Z"); d.setUTCDate(d.getUTCDate() + n); return d.toISOString().slice(0, 10); }
function _indeFr_(iso) { return iso ? iso.slice(8, 10) + "/" + iso.slice(5, 7) + "/" + iso.slice(0, 4) : ""; }
function _indeJson_(s, def) { try { var x = JSON.parse(String(s || "")); return x == null ? def : x; } catch (e) { return def; } }
function _indeH_(s) { return String(s == null ? "" : s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;"); }

var _INDE_SS_ = null;
function _indeSs_() {
  if (_INDE_SS_) return _INDE_SS_;
  var pr = PropertiesService.getScriptProperties(), id = pr.getProperty("INDE_SS");
  if (!id) {
    var lock = LockService.getScriptLock(); lock.waitLock(20000);
    try {
      id = pr.getProperty("INDE_SS");
      if (!id) { id = SpreadsheetApp.create("CRM HECG — Tableau de pilotage (données privées)").getId(); pr.setProperty("INDE_SS", id); }
    } finally { lock.releaseLock(); }
  }
  return (_INDE_SS_ = SpreadsheetApp.openById(id));
}
function _indeWs_(nom) {
  var ss = _indeSs_(), ws = ss.getSheetByName(nom), H = INDE_FEUILLES[nom];
  if (!ws) {
    ws = ss.insertSheet(nom);
    ws.getRange(1, 1, ws.getMaxRows(), H.length).setNumberFormat("@");
    ws.getRange(1, 1, 1, H.length).setValues([H]).setFontWeight("bold").setBackground("#1A4E8A").setFontColor("#ffffff");
    ws.setFrozenRows(1);
  }
  return ws;
}
function _indeLire_(nom) { var ws = _indeWs_(nom); return ws.getLastRow() < 2 ? [] : ws.getRange(2, 1, ws.getLastRow() - 1, INDE_FEUILLES[nom].length).getValues(); }
// Écrit (ou ajoute) la ligne dont la 1re colonne vaut « cle »
function _indePoser_(nom, cle, ligne) {
  var ws = _indeWs_(nom), d = _indeLire_(nom);
  ligne.forEach(function (v) { if (String(v).length > 49000) throw new Error("Trop de données pour cette fiche : supprimez d'anciennes notes."); });
  for (var i = 0; i < d.length; i++) if (String(d[i][0]) === String(cle)) { ws.getRange(i + 2, 1, 1, ligne.length).setValues([ligne]); return; }
  ws.appendRow(ligne);
}
function _indeJournal_(par, op, detail) {
  try { _indeWs_("JOURNAL").appendRow([Utilities.formatDate(new Date(), "Europe/Paris", "yyyy-MM-dd HH:mm"), par, op, String(detail || "").slice(0, 500)]); } catch (e) {}
  if (INDE_ACTIF) try { logAction_(par, "", "Modification", "Tableau de pilotage — " + op, "", String(detail || "").slice(0, 300)); } catch (e2) {}
}
function _indeVerrou_(f) { var l = LockService.getScriptLock(); l.waitLock(15000); try { return f(); } finally { l.releaseLock(); } }

// ── Paramétrage ─────────────────────────────────────────────────────────────
// Zone ouest du département (Salon, Istres, Miramas, Arles…), ajoutée le 30/12/2026
var INDE_OUEST = ["13300","13800","13118","13140","13250","13270","13230","13200","13104","13123","13129","13280","13310","13210","13150","13160","13103","13113","13116","13121","13330","13350","13370","13430","13440","13450","13460","13520","13550","13560","13570","13580","13630","13660","13670","13680","13690","13750","13810","13870","13890","13910","13930","13940","13980","13990"];
function _indeDefaut_() {
  var sect = [];
  for (var a = 1; a <= 16; a++) sect.push({ id: "M" + a, nom: "Marseille " + a + (a === 1 ? "er" : "e"), cps: ["130" + ("0" + a).slice(-2)], resp: "" });
  sect.push({ id: "EST", nom: "Marseille Est", resp: "", cps: ["13400", "13420", "13600", "13260", "13470", "13830", "13821", "13190", "13380", "13360", "13390", "13780", "13112", "13720", "13950", "13124", "13119"] });
  sect.push({ id: "NORD", nom: "Marseille Nord", resp: "", cps: ["13700", "13127", "13500", "13117", "13730", "13180", "13740", "13820", "13620", "13960", "13220", "13170", "13240", "13340", "13130", "13110", "13920"] });
  sect.push({ id: "AIX", nom: "Aix", resp: "", cps: ["13080", "13090", "13100", "13290", "13540", "13480", "13320", "13120", "13590", "13109", "13105", "13710", "13850", "13790", "13530", "13122", "13510", "13111", "13880", "13126", "13114"] });
  sect.push({ id: "AIXN", nom: "Aix Nord", resp: "", cps: ["13770", "13650", "13860", "13610", "13840", "13490", "13115", "13760", "13410", "13640", "84120", "84240", "84530", "84160"] });
  sect.push({ id: "OUEST", nom: "Salon – Istres – Arles", resp: "", cps: INDE_OUEST.slice() });
  return {
    debut: "2027-01-04", delaiSuivi: 30, noteSur: 20, ficheMode: "validee",
    statutsSans: ["En recherche", "Non su", ""],
    membres: [], classes: {}, secteurs: sect, zoneOuest: true, ouvert: { objectifs: true, perimetre: true, saisie: false }, delegations: [], suppleants: {},
    mails: {
      membre: { actif: true, freq: "hebdo", jour: 1, heure: 8, objet: "Votre avancement de la semaine", intro: "Voici où en est votre portefeuille.",
        blocs: { admission: true, suivi: true, visites: true, ateliers: true, entreprises: true, lycees: true } },
      cv: { actif: true, freq: "hebdo", jour: 2, heure: 8, objet: "CV manquants de vos étudiants", intro: "Il manque les CV des étudiants sans alternance ci-dessous. Merci de les récupérer et de les ajouter." },
      alternance: { actif: true, objetGain: "Bonne nouvelle : {etudiant} a une alternance", objetPerte: "{etudiant} n'a plus d'alternance" },
      rapport: { actif: true, freq: "hebdo", jour: 1, heure: 8 }
    }
  };
}
function _indeCfg_() {
  var def = _indeDefaut_(), l = _indeLire_("CONFIG").filter(function (r) { return r[0] === "config"; })[0], c = l ? _indeJson_(l[1], {}) : {};
  if (c.secteurs && !c.zoneOuest) {   // réglages enregistrés avant l'ajout de la zone ouest
    var pris = {}; c.secteurs.forEach(function (x) { (x.cps || []).forEach(function (q) { pris[q] = 1; }); });
    if (!c.secteurs.some(function (x) { return x.id === "OUEST"; })) c.secteurs.push({ id: "OUEST", nom: "Salon – Istres – Arles", resp: "", cps: INDE_OUEST.filter(function (q) { return !pris[q]; }) });
    c.zoneOuest = true;
  }
  Object.keys(def).forEach(function (k) { if (c[k] === undefined) c[k] = def[k]; });
  Object.keys(def.mails).forEach(function (k) { var m = c.mails[k] = c.mails[k] || {}; Object.keys(def.mails[k]).forEach(function (q) { if (m[q] === undefined) m[q] = def.mails[k][q]; }); });
  if (c.ouvert.perimetre === undefined) c.ouvert.perimetre = true;
  if (c.mails.membre.blocs.ateliers === undefined) c.mails.membre.blocs.ateliers = true;
  return c;
}
function _indeSauverCfg_(c, par) {
  if (!c || !Array.isArray(c.membres) || !Array.isArray(c.secteurs) || !c.mails || !/^\d{4}-\d{2}-\d{2}$/.test(String(c.debut))) throw new Error("Paramétrage incomplet.");
  var vu = {};
  c.secteurs.forEach(function (s) {
    if (!String(s.nom || "").trim()) throw new Error("Un secteur n'a pas de nom.");
    s.cps = (s.cps || []).map(function (x) { return String(x).replace(/\D/g, ""); }).filter(function (x) { return x.length === 5; });
    s.cps.forEach(function (x) { if (vu[x]) throw new Error("Le code postal " + x + " est à la fois dans « " + vu[x] + " » et « " + s.nom + " »."); vu[x] = s.nom; });
  });
  c.delaiSuivi = Math.max(1, +c.delaiSuivi || 30); c.noteSur = Math.max(1, +c.noteSur || 20);
  c.ouvert = { objectifs: !!(c.ouvert || {}).objectifs, perimetre: (c.ouvert || {}).perimetre !== false, saisie: !!(c.ouvert || {}).saisie };
  _indePoser_("CONFIG", "config", ["config", JSON.stringify(c), _indeAuj_(), par]); _indeOuvertMaj_(c);
}
function _indeCleClasse_(classe, campus) { return String(classe || "").trim() + "|" + (String(campus || "").toUpperCase() === "HECG_AIX" ? "HECG_AIX" : "HECG"); }

// Équipe (Personnel), comptes révoqués exclus de la liste mais reconnus comme auteurs
function _indeEquipe_(ss) {
  var d = getPersonnelDataCached_(ss), l = [], parNom = {};
  for (var i = 1; i < d.length; i++) {
    var ref = String(d[i][0] || "").trim(); if (!ref) continue;
    var n = String(d[i][1] || "").trim(), p = String(d[i][2] || "").trim(), rev = false;
    try { rev = _persoRevoque_(d, i); } catch (e) {}
    if (!rev) l.push({ ref: ref, nom: (p + " " + n).trim(), email: String(d[i][6] || "").trim().toLowerCase(), fonction: String(d[i][3] || "") });
    [p + " " + n, n + " " + p, ref, String(d[i][6] || "")].forEach(function (k) { k = _indeN_(k); if (k && !parNom[k]) parNom[k] = ref; });
  }
  return { liste: l, ref: function (nom) { return parNom[_indeN_(nom)] || ""; } };
}

// ── Secteurs ────────────────────────────────────────────────────────────────
// Délégations en cours : { type: { élément: délégation } }. Elles s'appliquent tant que le titulaire reste celui d'origine.
var INDE_DELEG_TYPES = { classe: "Classe", secteur: "Secteur", etu: "Étudiant", ent: "Entreprise", lycee: "Lycée" };
function _indeDeleg_(cfg) {
  var o = { classe: {}, secteur: {}, etu: {}, ent: {}, lycee: {} }, auj = _indeAuj_();
  (cfg.delegations || []).forEach(function (d) { if (o[d.t] && (!d.fin || d.fin >= auj)) o[d.t][String(d.el).toUpperCase()] = d; });
  return o;
}
function _indeVers_(D, t, el, base) { var d = D[t][String(el).toUpperCase()]; return d && d.de === base ? d.a : base; }
function _indeSecteurs_(cfg) {
  var parCp = {}, parVille = {}, D = _indeDeleg_(cfg);
  cfg.secteurs.map(function (s) { return { id: s.id, nom: s.nom, cps: s.cps, base: s.resp || "", resp: _indeVers_(D, "secteur", s.id, s.resp || "") }; }).forEach(function (s) { (s.cps || []).forEach(function (c) { parCp[c] = s; }); });
  Object.keys(INDE_COMMUNES).forEach(function (cp) { if (parCp[cp]) INDE_COMMUNES[cp].split(", ").forEach(function (v) { var k = _indeN_(v); if (!parVille[k]) parVille[k] = parCp[cp]; }); });
  return function (cp, ville) {
    cp = String(cp || "").replace(/\D/g, "");
    if (parCp[cp]) return parCp[cp];
    var v = _indeN_(ville), m = v.match(/^marseille\D*(\d{1,2})\b/);
    if (m) return parCp["130" + ("0" + m[1]).slice(-2)] || null;
    v = v.replace(/ cedex.*$/, "").replace(/^st /, "saint ").replace(/^ste /, "sainte ");
    return parVille[v] || null;
  };
}

// ── Lecture du CRM ──────────────────────────────────────────────────────────
function _indeSituation_(statut, cfg) {
  if (/altern|apprenti|contrat/i.test(statut)) return "alt";
  return cfg.statutsSans.indexOf(statut) !== -1 ? "sans" : "autre";
}
function _indeEtus_(ss, cfg) {
  var d = getSheetSafe_(ss, "ETUDIANTS").getDataRange().getValues(), H = d[0].map(function (h) { return _indeN_(h); });
  var cC = H.indexOf("date creation"), out = [];
  for (var i = 1; i < d.length; i++) {
    var r = d[i], id = String(r[0] || "").trim(); if (!id || id.toUpperCase() === "ETU000X") continue;
    var typo = _indeN_(r[20]).replace(/ /g, ""), statut = String(r[13] || "").trim();
    out.push({ id: id, nom: String(r[2] || "").trim(), prenom: String(r[3] || "").trim(), classe: String(r[14] || "").trim(), campus: String(r[22] || "").trim() || "HECG",
      typo: String(r[20] || "").trim(), actif: typo === "inscrit" || typo === "preinscrit", pre: typo === "preinscrit", cvAt: _indeN_(r[15]) === "oui", liAt: _indeN_(r[16]) === "oui",
      statut: statut, sit: _indeSituation_(statut, cfg), idEnt: String(r[11] || "").trim(), ent: String(r[21] || "").trim(), ref: String(r[7] || "").trim(),
      crea: cC >= 0 ? _indeJour_(r[cC]) : "", cvCrm: /^http/i.test(String(r[6] || "").trim()), cvSite: /^oui|actualiser/.test(_indeN_(r[24])), cvVieux: /actualiser/.test(_indeN_(r[24])) });
  }
  return out;
}
function _indeEnts_(ss) {
  var d = getSheetSafe_(ss, "PARTENARIAT").getDataRange().getValues(), C = _adrColsLecture_(d[0]), cC = d[0].map(function (h) { return _indeN_(h); }).indexOf("date creation");
  var ents = {}, conts = [], adr = {};
  for (var i = 1; i < d.length; i++) {
    var r = d[i], idE = String(r[1] || "").trim(), k = idE.toUpperCase(); if (!k) continue;
    if (!ents[k]) { ents[k] = { id: idE, nom: String(r[2] || "").trim(), rang: i }; adr[k] = []; }
    adr[k].push(_adrDeLigne_(r, C));
    conts.push({ id: String(r[0] || "").trim(), ent: k, nom: (String(r[4] || "").trim() + " " + String(r[3] || "").trim()).trim(), mail: String(r[6] || "").trim().toLowerCase(), crea: cC >= 0 ? _indeJour_(r[cC]) : "", rang: i });
  }
  Object.keys(ents).forEach(function (k) {
    var a = _adrReference_(adr[k]) || {};
    ents[k].cp = String(a.cp || ""); ents[k].ville = String(a.ville || ""); ents[k].siret = String(a.siret || "") || _siretDesLignes_(adr[k]);
  });
  return { ents: ents, conts: conts };
}
// Dernier échange de l'équipe par étudiant (carnet de route)
function _indeCarnet_(ss, eq) {
  var d = getSheetSafe_(ss, "Carnet_route").getDataRange().getValues(), o = {}, auj = _indeAuj_();
  for (var i = 1; i < d.length; i++) {
    var id = String(d[i][0] || "").trim(), ref = id ? eq.ref(d[i][1]) : ""; if (!ref) continue;   // seules les notes d'un membre de l'équipe comptent (ni étudiant, ni automate)
    var j = _indeJour_(d[i][2]), x = o[id] || (o[id] = { ech: "", par: "", visC: "" }), m = String(d[i][3] || "").match(/^🏢 Visite en entreprise du (\d{2}\/\d{2}\/\d{4})/);
    if (j > x.ech) { x.ech = j; x.par = ref; }
    if (m) { var v = _indeJour_(m[1]); if (v > x.visC && v <= auj) x.visC = v; }
  }
  return o;
}
// Visites : LECTURE SEULE de l'onglet « Suivi des RDV » de Vie scolaire (vs_suivi.gs), avec ses règles :
// alternant = _vsuAlternant_, visité = au moins un RDV « Honoré » dans l'année scolaire, responsable = RDV_REFERENTS.
function _indeVisites_(ss, eq) {
  var an = _ckAnneeCourante_(), refs = _rdvReferents_(ss, an), o = {}, auj = _indeAuj_();
  Object.keys(refs).forEach(function (id) { if (refs[id].nom || refs[id].email) o[id] = { ref: eq.ref(refs[id].email) || eq.ref(refs[id].nom), nom: refs[id].nom, vis: "", plan: "", l: [] }; });
  _rdvLire_(ss).forEach(function (v) {
    if (v.annee !== an) return;
    var x = o[v.etuId] || (o[v.etuId] = { ref: "", nom: "", vis: "", plan: "", l: [] }), j = v.date || v.datePris;
    x.l.push({ d: j, s: v.statut, v: v.visiteur, e: v.entreprise, c: v.commentaire });
    if (v.statut === "Honoré") { x.ok = 1; if (j > x.vis) { x.vis = j; x.par = v.visiteur; } }
    else if ((v.statut === "Planifié" || v.statut === "Reporté") && j >= auj && (!x.plan || j < x.plan)) x.plan = j;
  });
  return { annee: an, o: o };
}
// Démarches typées du carnet d'échange des entreprises
function _indeDemarches_(ss, eq, debut) {
  var ws = ss.getSheetByName("SUIVI_PARTENARIAT") || ss.getSheetByName("Suivi_partenariat"), out = []; if (!ws || ws.getLastRow() < 2) return out;
  ws.getDataRange().getValues().slice(1).forEach(function (r) {
    var m = String(r[3] || "").match(/^.{0,4}Démarche (physique|mail|téléphone) du (\d{2}\/\d{2}\/\d{4})(?: — ([\s\S]*))?/); if (!m) return;
    var j = _indeJour_(m[2]); if (j < debut) return;
    out.push({ ent: String(r[0] || "").trim().toUpperCase(), d: j, c: m[1] === "téléphone" ? "tel" : m[1], ref: eq.ref(r[1]), a: String(r[1] || ""), t: String(m[3] || "").slice(0, 200) });
  });
  return out;
}
function _indeFiches_(ss) {
  var o = {}, w1 = ss.getSheetByName("FICHES_POSITIONNEMENT"), w2 = ss.getSheetByName("FP2_ETUDIANTS");
  if (w1 && w1.getLastRow() > 1) w1.getDataRange().getValues().slice(1).forEach(function (r) { if (r[8]) o[String(r[0]).trim()] = String(r[8]); });
  if (w2 && w2.getLastRow() > 1) w2.getDataRange().getValues().slice(1).forEach(function (r) { if (r[12] && String(r[13]) === "fait") o[String(r[0]).trim()] = String(r[12]); });
  return o;
}
function _indeSuivis_() { var o = {}; _indeLire_("SUIVI").forEach(function (r) { o[String(r[0])] = _indeJson_(r[1], {}); }); return o; }

function _indeLycees_(cfg, sect) {
  var D = _indeDeleg_(cfg);
  return _indeLire_("LYCEES").map(function (r) {
    var f = _indeJson_(r[1], {}), s = _indeJson_(r[2], {}), sc = sect(f.cpGeo || f.cp, f.ville);
    f.uai = String(r[0]); f.s = s; f.sect = sc ? sc.id : ""; f.base = s.resp || (sc ? sc.base : "") || "";
    f.resp = _indeVers_(D, "lycee", f.uai, f.base); if (f.resp === f.base && !s.resp && sc) f.resp = sc.resp;
    return f;
  });
}
function _indePageLycees_(ss) {   // page « Lycées » : mêmes fiches que le tableau de pilotage
  var cfg = _indeCfg_(), eq = _indeEquipe_(ss);
  return { success: true, actif: INDE_ACTIF, auj: _indeAuj_(), lycees: _indeLycees_(cfg, _indeSecteurs_(cfg)), equipe: eq.liste.map(function (m) { return { ref: m.ref, nom: m.nom }; }), secteurs: cfg.secteurs.map(function (s) { return { id: s.id, nom: s.nom, resp: _indeVers_(_indeDeleg_(cfg), "secteur", s.id, s.resp || "") }; }) };
}
// Fiche détaillée ouverte depuis le tableau : carnet d'échange + RDV
function _indeNotes_(ss, type, id) {
  var k = String(id).trim().toUpperCase(), ent = type === "ent", ws = ent ? (ss.getSheetByName("SUIVI_PARTENARIAT") || ss.getSheetByName("Suivi_partenariat")) : getSheetSafe_(ss, "Carnet_route");
  var l = !ws || ws.getLastRow() < 2 ? [] : ws.getDataRange().getValues().slice(1).filter(function (r) { return String(r[0]).trim().toUpperCase() === k; }).map(function (r) { return { d: _indeJour_(r[2]), a: String(r[1] || ""), t: String(r[3] || "") }; });
  var o = { success: true, notes: l.reverse().slice(0, 60) };
  if (ent) o.contacts = _indeEnts_(ss).conts.filter(function (c) { return c.ent === k; }).map(function (c) { return { nom: c.nom, mail: c.mail, crea: c.crea }; });
  else { var v = _indeVisites_(ss, _indeEquipe_(ss)).o[String(id).trim()]; o.rdv = v ? v.l : []; o.fichiers = (_indeSuivis_()[String(id).trim()] || {}).fichiers || []; }
  return o;
}

// ── Calcul du tableau ───────────────────────────────────────────────────────
function _indeRespBase_(e, s, cfg) { return (s && s.resp) || cfg.classes[_indeCleClasse_(e.classe, e.campus)] || e.ref || ""; }
function _indeResp_(e, s, cfg, D) {
  D = D || _indeDeleg_(cfg); var b = _indeRespBase_(e, s, cfg), r = _indeVers_(D, "etu", e.id, b);
  return r !== b ? r : _indeVers_(D, "classe", _indeCleClasse_(e.classe, e.campus), b);
}
function _indeTableau_(ss) {
  var cfg = _indeCfg_(), eq = _indeEquipe_(ss), auj = _indeAuj_(), sect = _indeSecteurs_(cfg), suivis = _indeSuivis_(), fiches = _indeFiches_(ss);
  var carnet = _indeCarnet_(ss, eq), RV = _indeVisites_(ss, eq), P = _indeEnts_(ss), tous = _indeEtus_(ss, cfg), etat = {}, limite = _indePlus_(auj, -cfg.delaiSuivi), DL = _indeDeleg_(cfg);
  function respEnt(E, sc) { var b = sc ? sc.base : "", r = _indeVers_(DL, "ent", E.id, b); return r !== b ? r : (sc ? sc.resp : ""); }
  function sien(E, sc, ref) { return !!ref && ((sc && (sc.resp === ref || sc.base === ref)) || respEnt(E, sc) === ref); }
  _indeLire_("ETAT").forEach(function (r) { etat[String(r[0])] = r; });

  var etus = tous.filter(function (e) { return e.actif; }).map(function (e) {
    var s = suivis[e.id] || {}, c = carnet[e.id] || {}, t = etat[e.id], E = P.ents[e.idEnt.toUpperCase()], sc = E ? sect(E.cp, E.ville) : null;
    var rv = RV.o[e.id] || {}, resp = _indeResp_(e, s, cfg, DL), alterne = _vsuAlternant_({ statut: e.statut, idEnt: e.idEnt });
    var fiche = s.fiche && s.fiche.etat ? s.fiche.etat === "faite" : cfg.ficheMode === "auto" && !!fiches[e.id];
    var depuis = t ? _indeJour_(t[6]) : "", sansDepuis = depuis || e.crea;   // inconnu = plus ancien que le module
    var suiviOk = !!c.ech && c.ech >= limite;
    return { id: e.id, nom: e.nom, prenom: e.prenom, classe: e.classe, campus: e.campus, typo: e.typo, statut: e.statut, sit: e.sit, resp: resp, base: _indeRespBase_(e, s, cfg), entR: E ? respEnt(E, sc) : "", refCrm: e.ref,
      ent: E ? E.nom : e.ent, idEnt: E ? E.id : "", sect: sc ? sc.id : "", crea: e.crea, pre: e.pre ? 1 : 0, adm: e.pre && !s.dispense ? 1 : 0,
      dispense: s.dispense ? (s.motifDispense || "Sans motif") : "",
      q: (s.fichiers || []).length, note: s.note === undefined || s.note === "" ? "" : +s.note, sur: s.sur || cfg.noteSur, entr: s.entretien || "", entrPar: s.entretienPar || "",
      fiche: fiche ? 1 : 0, ficheUrl: fiches[e.id] || "", ech: c.ech || "", echPar: c.par || "",
      aVis: alterne ? 1 : 0, visOk: rv.ok ? 1 : 0, vis: rv.vis || "", visPar: rv.par || "", visPlan: rv.plan || "", visC: !rv.ok && c.visC ? c.visC : "", rv: rv.ref || (rv.nom ? "" : resp), rvNom: rv.nom || "", rvAuto: rv.nom || rv.ref ? 0 : 1,
      cvAt: e.cvAt ? 1 : 0, liAt: e.liAt ? 1 : 0, crmAt: s.presCrm || "", contra: (e.sit === "sans" && e.idEnt) || (e.sit === "alt" && !e.idEnt && !e.ent) ? 1 : 0,
      sansDepuis: e.sit === "sans" ? sansDepuis : "", suiviOk: suiviOk ? 1 : 0, alerteSuivi: e.sit === "sans" && !s.dispense && !suiviOk && (!sansDepuis || sansDepuis <= limite) ? 1 : 0,
      cvDu: !s.dispense && (e.sit === "sans" || (e.sit === "alt" && /^\s*HECG\s*$/i.test((E || {}).nom || e.ent))) ? 1 : 0, cvCrm: e.cvCrm ? 1 : 0, cvSite: e.cvSite ? 1 : 0, cvVieux: e.cvVieux ? 1 : 0 };
  });

  // Entreprises et contacts ajoutés depuis le début du suivi
  var parSiret = {}, parNom = {}, parMail = {}, parId = {};
  Object.keys(P.ents).forEach(function (k) {
    var E = P.ents[k];
    if (E.siret) (parSiret[E.siret] = parSiret[E.siret] || []).push(E);
    if (E.nom && E.cp) { var n = _indeN_(E.nom).replace(/\b(sarl|sas|sasu|eurl|sa|sci|selarl)\b/g, "").replace(/ +/g, " ").trim() + "|" + E.cp; (parNom[n] = parNom[n] || []).push(E); E._n = n; }
  });
  P.conts.forEach(function (c) { parId[c.id] = c; if (c.mail) (parMail[c.mail] = parMail[c.mail] || []).push(c); });
  function plusAncien(l, x) { return (l || []).filter(function (y) { return y !== x && y.rang < x.rang; })[0]; }
  var crees = {}, creations = _indeLire_("CREATIONS").map(function (r) {
    var c = parId[String(r[0])], E = P.ents[String(r[1]).trim().toUpperCase()], j = _indeJour_(r[3]);
    if (!c || !E || j < cfg.debut) return null;   // supprimé depuis, ou avant le début du suivi
    var s = sect(E.cp, E.ville), ref = String(r[4] || ""), nv = String(r[2]) === "Oui", dbl = "", o, manque = [];
    if (nv && E.siret && (o = plusAncien(parSiret[E.siret], E))) dbl = "Même SIRET que « " + o.nom + " » (" + o.id + ")";
    else if (nv && (o = plusAncien(parNom[E._n], E))) dbl = "Même nom et même code postal que " + o.id;
    else if (c.mail && (o = plusAncien(parMail[c.mail], c))) dbl = "Contact déjà présent (même mail) chez « " + (P.ents[o.ent] || {}).nom + " »";
    if (!E.siret) manque.push("SIRET"); if (!E.cp) manque.push("code postal");
    if (nv && !dbl && ref) crees[E.id.toUpperCase()] = { ref: ref, date: j, hors: !sien(E, s, ref) };
    return { idEnt: E.id, ent: E.nom, contact: c.nom, date: j, ref: ref, auteur: String(r[5] || ""), nv: nv ? 1 : 0, cp: E.cp, ville: E.ville, sect: s ? s.id : "", respSect: s ? s.resp : "",
      hors: ref && !sien(E, s, ref) ? 1 : 0, dbl: dbl, manque: manque.join(" et "), ok: !dbl && !manque.length && ref ? 1 : 0 };
  }).filter(Boolean);

  var mvts = _indeLire_("MOUVEMENTS").map(function (r) { return { date: _indeJour_(r[0]), id: String(r[1]), etu: String(r[2]), classe: String(r[3]), type: String(r[4]), avant: String(r[5]), apres: String(r[6]), idEnt: String(r[7]), resp: String(r[8]) }; });
  var gain = {}; mvts.forEach(function (m) { if (m.type !== "Perte") gain[m.id + "|" + m.idEnt.toUpperCase()] = m.date; });
  var placements = etus.filter(function (e) { return e.sit === "alt" && crees[e.idEnt.toUpperCase()]; }).map(function (e) {
    var c = crees[e.idEnt.toUpperCase()];
    return { id: e.id, etu: (e.prenom + " " + e.nom).trim(), classe: e.classe, ent: e.ent, idEnt: e.idEnt, sect: e.sect, ref: c.ref, hors: c.hors ? 1 : 0, date: gain[e.id + "|" + e.idEnt.toUpperCase()] || "", creee: c.date };
  });

  var ents = Object.keys(P.ents).map(function (k) { var E = P.ents[k], sc = sect(E.cp, E.ville); return [E.id, E.nom, E.cp, E.ville, sc ? sc.id : "", E.siret ? 1 : 0, respEnt(E, sc), sc ? sc.base : ""]; });
  var lycees = _indeLycees_(cfg, sect);
  var classes = {}; tous.forEach(function (e) { if (e.classe && e.actif) { var k = _indeCleClasse_(e.classe, e.campus); classes[k] = (classes[k] || 0) + 1; } });
  var pr = PropertiesService.getScriptProperties();
  var nomEtu = {}; etus.forEach(function (e) { nomEtu[e.id.toUpperCase()] = (e.prenom + " " + e.nom).trim() + " (" + e.classe + ")"; });
  var nomLyc = {}; lycees.forEach(function (l) { nomLyc[l.uai.toUpperCase()] = l.nom; });
  // Libellé de chaque délégation et nombre d'éléments réellement concernés
  var delegs = (cfg.delegations || []).map(function (d) {
    var K = String(d.el).toUpperCase(), sc = cfg.secteurs.filter(function (s) { return String(s.id).toUpperCase() === K; })[0], active = !d.fin || d.fin >= auj, base = d.de;
    if (d.t === "secteur") base = sc ? sc.resp || "" : null; else if (d.t === "ent") { var En = P.ents[K]; base = En ? (sect(En.cp, En.ville) || {}).base || "" : null; }
    else if (d.t === "lycee") base = (lycees.filter(function (l) { return l.uai.toUpperCase() === K; })[0] || {}).base; else if (d.t === "etu") base = (etus.filter(function (e) { return e.id.toUpperCase() === K; })[0] || {}).base;
    else if (!etus.some(function (e) { return e.base === d.de && _indeCleClasse_(e.classe, e.campus).toUpperCase() === K; })) base = null;
    return { id: d.id, t: d.t, el: d.el, de: d.de, a: d.a, fin: d.fin || "", le: d.le, ok: active && base === d.de ? 1 : 0, exp: active ? 0 : 1,
      lib: d.t === "secteur" ? (sc || {}).nom || d.el : d.t === "ent" ? (P.ents[K] || {}).nom || d.el : d.t === "lycee" ? nomLyc[K] || d.el : d.t === "etu" ? nomEtu[K] || d.el : String(d.el).replace("|HECG_AIX", " (Aix)").replace("|HECG", "") };
  });
  return { success: true, actif: INDE_ACTIF, delegs: delegs, secteurs: cfg.secteurs.map(function (s) { return { id: s.id, nom: s.nom, cps: s.cps, base: s.resp || "", resp: _indeVers_(DL, "secteur", s.id, s.resp || "") }; }), auj: auj, cfg: cfg, equipe: eq.liste, classes: classes, communes: INDE_COMMUNES, etus: etus, ents: ents, demarches: _indeDemarches_(ss, eq, cfg.debut), anneeRdv: RV.annee, histo: _indeLire_("HISTO").slice(-120).map(function (h) { return { d: _indeJour_(h[0]), m: _indeJson_(h[1], {}) }; }), creations: creations, placements: placements,
    mvts: mvts.filter(function (m) { return m.date >= _indePlus_(auj, -90); }), lycees: lycees, releve: pr.getProperty("INDE_RELEVE") || "", bascule: pr.getProperty("INDE_BASCULE_PRE") || "", erreur: pr.getProperty("INDE_ERREUR") || "" };
}

// ── Relevé périodique (greffé sur auditAdressesTick, au plus toutes les 15 min) ──
function _indeAuto_() {
  var pr = PropertiesService.getScriptProperties(), t = +(pr.getProperty("INDE_TICK") || 0);
  if (!pr.getProperty("INDE_BASCULE_PRE")) _indeBasculePreinscrits_(SpreadsheetApp.openById(INDE_CRM));
  if (Date.now() - t < 14 * 60000) return;
  pr.setProperty("INDE_TICK", String(Date.now()));
  try {
    _indeReleve_(SpreadsheetApp.openById(INDE_CRM));
    if (!pr.getProperty("INDE_LYC_IMPORT")) { _indeImportLycees_("Import initial"); }
    _indeHisto_(SpreadsheetApp.openById(INDE_CRM));
    _indeMailsAuto_(SpreadsheetApp.openById(INDE_CRM));
    pr.deleteProperty("INDE_ERREUR");
  } catch (e) { pr.setProperty("INDE_ERREUR", _indeAuj_() + " : " + String(e).slice(0, 300)); throw e; }
}
// Une photo par jour des avancements, pour afficher leur évolution
function _indeHisto_(ss) {
  var auj = _indeAuj_(), pr = PropertiesService.getScriptProperties(); if (pr.getProperty("INDE_HISTO_JOUR") === auj) return;
  var T = _indeTableau_(ss), m = {}, refs = { "": 1 }; T.etus.forEach(function (e) { if (e.resp) refs[e.resp] = 1; if (e.rv) refs[e.rv] = 1; });
  Object.keys(refs).forEach(function (k) { var B = _indeBilan_(T, k); m[k] = { a: [B.admis, B.nouveaux.length], v: [B.visites, B.aVisiter.length], w: [B.formes, B.sans.length] }; });
  _indePoser_("HISTO", auj, [auj, JSON.stringify(m)]); pr.setProperty("INDE_HISTO_JOUR", auj);
}
function _indeReleve_(ss) {
  var cfg = _indeCfg_(), eq = _indeEquipe_(ss), auj = _indeAuj_(), etus = _indeEtus_(ss, cfg), d = _indeLire_("ETAT"), av = {}, premier = !d.length, mv = [], change = premier, suivis = _indeSuivis_();
  d.forEach(function (r) { av[String(r[0])] = r; });
  var ents = null, nouv = etus.map(function (e) {
    var a = av[e.id], act = e.actif ? "1" : "0", l = [e.id, e.sit, e.idEnt, e.ent, act, "", ""];
    if (!a) {
      if (!premier) { l[5] = e.actif ? auj : ""; l[6] = auj; change = true; if (e.actif && e.sit === "alt") mv.push([e, "Gain", ""]); }
      return l;
    }
    l[5] = _indeJour_(a[5]); l[6] = _indeJour_(a[6]);
    if (String(a[4]) !== "1" && e.actif) l[5] = auj;
    if (String(a[1]) !== e.sit) l[6] = auj;
    if (e.actif && String(a[1]) !== e.sit && (e.sit === "alt" || String(a[1]) === "alt")) mv.push([e, e.sit === "alt" ? "Gain" : "Perte", String(a[3])]);
    else if (e.actif && e.sit === "alt" && e.idEnt && String(a[2]) && e.idEnt.toUpperCase() !== String(a[2]).toUpperCase()) mv.push([e, "Changement", String(a[3])]);
    for (var i = 0; i < 5 && !change; i++) if (String(a[i]) !== String(l[i])) change = true;
    return l;
  });
  if (!etus.length) throw new Error("Lecture des étudiants vide : relevé annulé.");
  if (change) {
    var ws = _indeWs_("ETAT");
    if (ws.getMaxRows() < nouv.length + 1) { ws.insertRowsAfter(ws.getMaxRows(), nouv.length + 1 - ws.getMaxRows()); ws.getRange(1, 1, ws.getMaxRows(), 7).setNumberFormat("@"); }
    ws.getRange(2, 1, nouv.length, 7).setValues(nouv);
    if (ws.getLastRow() > nouv.length + 1) ws.getRange(nouv.length + 2, 1, ws.getLastRow() - nouv.length - 1, 7).clearContent();
  }
  // Créations d'entreprises / contacts : date de création du CRM + auteur retrouvé dans l'HISTORIQUE
  var P = _indeEnts_(ss), vus = {}, aj = [], depuis = _indePlus_(auj, -45);
  if (depuis < "2026-12-30") depuis = "2026-12-30";
  _indeLire_("CREATIONS").forEach(function (r) { vus[String(r[0])] = 1; });
  var neufs = P.conts.filter(function (c) { return c.id && !vus[c.id] && c.crea && c.crea >= depuis; });
  if (neufs.length) {
    var wh = getSheetSafe_(ss, "HISTORIQUE"), n = wh.getLastRow(), deb = Math.max(2, n - 7999), H = n > 1 ? wh.getRange(deb, 1, n - deb + 1, 8).getValues() : [];
    H = H.filter(function (r) { return String(r[4]) === "Création" && /^(Entreprise|Contact)$/.test(String(r[5])); });
    neufs.forEach(function (c) {
      var l = H.filter(function (r) { return String(r[6]).trim().toUpperCase() === c.ent && _indeJour_(r[1]) === c.crea; });
      var x = l.filter(function (r) { var t = _indeN_(r[7]); return (c.mail && t.indexOf(_indeN_(c.mail)) !== -1) || (c.nom && t.indexOf(_indeN_(c.nom)) !== -1); })[0] || (l.length === 1 ? l[0] : null);
      aj.push([c.id, P.ents[c.ent].id, x && String(x[5]) === "Entreprise" ? "Oui" : "Non", c.crea, x ? eq.ref(x[2]) : "", x ? String(x[2]) : "Import / auteur inconnu"]);
    });
    var wc = _indeWs_("CREATIONS"); wc.getRange(wc.getLastRow() + 1, 1, aj.length, 6).setNumberFormat("@").setValues(aj);
  }
  if (mv.length) {
    var lignes = mv.map(function (m) {
      var e = m[0], E = P.ents[e.idEnt.toUpperCase()], resp = _indeResp_(e, suivis[e.id], cfg), nom = (e.prenom + " " + e.nom).trim(), apres = m[1] === "Perte" ? "" : (E ? E.nom : e.ent), st = "";
      try { st = _indeMailAlternance_(cfg, eq, e, nom, m[1], m[2], apres, resp); } catch (x) { st = "Erreur : " + x; }
      return [auj, e.id, nom, e.classe, m[1], m[2], apres, m[1] === "Perte" ? "" : e.idEnt, resp, st];
    });
    var wm = _indeWs_("MOUVEMENTS"); wm.getRange(wm.getLastRow() + 1, 1, lignes.length, 10).setNumberFormat("@").setValues(lignes);
  }
  PropertiesService.getScriptProperties().setProperty("INDE_RELEVE", Utilities.formatDate(new Date(), "Europe/Paris", "dd/MM/yyyy HH:mm"));
  return { mouvements: mv.length, creations: aj.length };
}

// ── Lycées : annuaire officiel de l'Éducation nationale ─────────────────────
function _indeImportLycees_(par) {
  var w = 'type_etablissement="Lycée" and etat="OUVERT" and (code_departement="013" or code_commune in ("84089","84009","84147","84133","84002","84014","84026","84052","84076"))';
  var ch = "identifiant_de_l_etablissement,nom_etablissement,statut_public_prive,adresse_1,adresse_2,code_postal,code_commune,nom_commune,telephone,mail,web,voie_generale,voie_technologique,voie_professionnelle,post_bac,siren_siret,libelle_nature";
  var rep = UrlFetchApp.fetch("https://data.education.gouv.fr/api/explore/v2.1/catalog/datasets/fr-en-annuaire-education/exports/json?where=" + encodeURIComponent(w) + "&select=" + encodeURIComponent(ch), { muteHttpExceptions: true });
  if (rep.getResponseCode() !== 200) throw new Error("Annuaire de l'Éducation nationale indisponible (" + rep.getResponseCode() + ").");
  var L = JSON.parse(rep.getContentText()).filter(function (x) { return !/^SECTION/.test(String(x.libelle_nature)); });   // sections rattachées à un lycée déjà listé
  if (L.length < 20) throw new Error("Réponse de l'annuaire incomplète (" + L.length + " lycées) : import annulé.");
  return _indeVerrou_(function () {
    var d = _indeLire_("LYCEES"), idx = {}, n = 0, maj = 0, auj = _indeAuj_();
    d.forEach(function (r, i) { idx[String(r[0])] = i; });
    L.forEach(function (x) {
      var cc = String(x.code_commune || ""), arr = /^132(0[1-9]|1[0-6])$/.test(cc) ? "130" + cc.slice(3) : "";
      var f = { nom: String(x.nom_etablissement || "").replace(/\s+/g, " ").trim(), type: String(x.statut_public_prive || ""), adresse: [x.adresse_1, x.adresse_2].filter(Boolean).join(", "), cp: String(x.code_postal || ""), cpGeo: arr,
        ville: arr ? "Marseille " + (+arr.slice(3)) + (arr === "13001" ? "er" : "e") : String(x.nom_commune || ""), tel: String(x.telephone || ""), mail: String(x.mail || ""), web: String(x.web || ""), siret: String(x.siren_siret || ""),
        voies: [x.voie_generale === "1" && "Général", x.voie_technologique === "1" && "Techno", x.voie_professionnelle === "1" && "Pro", String(x.post_bac) === "1" && "Post-bac"].filter(Boolean).join(", ") };
      var u = String(x.identifiant_de_l_etablissement);
      if (idx[u] === undefined) { d.push([u, JSON.stringify(f), "{}", auj, par]); n++; }
      else { d[idx[u]][1] = JSON.stringify(f); maj++; }
    });
    var ws = _indeWs_("LYCEES");
    if (ws.getMaxRows() < d.length + 1) ws.insertRowsAfter(ws.getMaxRows(), d.length + 1 - ws.getMaxRows());
    ws.getRange(2, 1, d.length, 5).setNumberFormat("@").setValues(d);
    PropertiesService.getScriptProperties().setProperty("INDE_LYC_IMPORT", auj);
    return { nouveaux: n, misAJour: maj };
  });
}

// ── Mails ───────────────────────────────────────────────────────────────────
// Garde-fou : en bêta, rien ne peut partir ailleurs que chez le compte maître.
function _indeEnvoyer_(dest, objet, html) {
  dest = String(dest || "").trim().toLowerCase();
  if (!INDE_ACTIF && dest !== INDE_MAITRE) throw new Error("Bêta : envoi vers l'équipe bloqué.");
  if (dest.indexOf("@") === -1) throw new Error("Adresse mail manquante.");
  GmailApp.sendEmail(dest, "[HECG] " + objet, "", { htmlBody: html, from: SENDER_EMAIL, name: "CRM HECG" });
  _indeJournal_("Automatique", "Mail", dest + " — " + objet);
}
function _indeCadre_(titre, corps) {
  return '<div style="font-family:Arial,sans-serif;max-width:620px;margin:0 auto;color:#334155;font-size:14px;line-height:1.5"><h2 style="color:#1A4E8A;font-size:20px;margin:0 0 12px">' + _indeH_(titre) + "</h2>" + corps + '<p style="font-size:11px;color:#94a3b8;margin-top:24px">CRM HECG — message automatique.</p></div>';
}
function _indePct_(a, b) { return b ? Math.round(100 * a / b) : 100; }
function _indeLigne_(lib, a, b) {
  var p = _indePct_(a, b), c = p >= 80 ? "#15803d" : p >= 50 ? "#b45309" : "#b91c1c";
  return '<tr><td style="padding:7px 0;border-bottom:1px solid #e2e8f0">' + _indeH_(lib) + '</td><td style="padding:7px 0;border-bottom:1px solid #e2e8f0;text-align:right">' + a + " sur " + b + '</td><td style="padding:7px 0 7px 16px;border-bottom:1px solid #e2e8f0;text-align:right;font-weight:bold;color:' + c + '">' + (b ? p + " %" : "—") + "</td></tr>";
}
function _indeNoms_(l) { return l.map(function (e) { return _indeH_((e.prenom + " " + e.nom).trim()) + (e.classe ? " (" + _indeH_(e.classe) + ")" : ""); }).join(", "); }
function _indeLundi_(iso) { var d = new Date(iso + "T12:00:00Z"), j = (d.getUTCDay() + 6) % 7; return _indePlus_(iso, -j); }
function _indeQOk_(e) { return !!e.q && e.note !== ""; }
function _indeBilan_(T, ref) {
  var E = T.etus.filter(function (e) { return !ref || e.resp === ref; }), N = E.filter(function (e) { return e.adm; }), S = E.filter(function (e) { return e.sit === "sans" && !e.dispense; }), C = E.filter(function (e) { return e.cvDu; });
  var A = T.etus.filter(function (e) { return e.aVis && (!ref || e.rv === ref); });
  var K = T.creations.filter(function (c) { return !ref || c.ref === ref; }), Y = T.lycees.filter(function (l) { return !ref || l.resp === ref; }), f = function (l, t) { return l.filter(t).length; };
  return { nouveaux: N, q: f(N, _indeQOk_), fiche: f(N, function (e) { return e.fiche; }), entr: f(N, function (e) { return e.entr; }), admis: f(N, function (e) { return _indeQOk_(e) && e.fiche && e.entr; }),
    sans: S, suivis: f(S, function (e) { return e.suiviOk; }), relancer: E.filter(function (e) { return e.alerteSuivi; }), aVisiter: A, visites: f(A, function (e) { return e.visOk; }), formes: f(S, function (e) { return e.cvAt && e.liAt && e.crmAt; }), cvDus: C, cvManque: C.filter(function (e) { return !e.cvCrm || !e.cvSite; }),
    creations: K, lycees: Y, lycContact: f(Y, function (l) { return l.s.etat && l.s.etat !== "À contacter"; }), lycOk: f(Y, function (l) { return l.s.etat === "Présentation obtenue"; }) };
}
function _indeMailMembre_(T, m) {
  var B = _indeBilan_(T, m.ref), c = T.cfg.mails.membre, b = c.blocs, h = "<p>Bonjour " + _indeH_(m.nom.split(" ")[0]) + ",</p><p>" + _indeH_(c.intro) + '</p><table style="width:100%;border-collapse:collapse;font-size:14px">', n = B.nouveaux.length, lundi = _indeLundi_(_indePlus_(T.auj, -1));
  if (b.admission) h += _indeLigne_("Préinscrits admis (dossier complet)", B.admis, n) + _indeLigne_("Questionnaires passés et notés", B.q, n) + _indeLigne_("Fiches de positionnement", B.fiche, n) + _indeLigne_("Rendez-vous physiques", B.entr, n);
  if (b.suivi) h += _indeLigne_("Étudiants sans alternance suivis ce mois-ci", B.suivis, B.sans.length);
  if (b.visites) h += _indeLigne_("Alternants visités en entreprise", B.visites, B.aVisiter.length);
  if (b.ateliers) h += _indeLigne_("Étudiants sans alternance formés (ateliers)", B.formes, B.sans.length);
  if (b.entreprises && m.objectif) h += _indeLigne_("Contacts d'entreprises ajoutés sur la semaine", B.creations.filter(function (x) { return x.ok && x.date >= lundi; }).length, m.objectif);
  if (b.lycees && B.lycees.length) h += _indeLigne_("Lycées contactés", B.lycContact, B.lycees.length);
  h += "</table>";
  if (b.suivi && B.relancer.length) h += '<p style="margin-top:18px"><b>À contacter en priorité</b> (aucun échange depuis plus de ' + T.cfg.delaiSuivi + " jours) : " + _indeNoms_(B.relancer.slice(0, 25)) + (B.relancer.length > 25 ? " et " + (B.relancer.length - 25) + " autres" : "") + ".</p>";
  return { objet: c.objet, html: _indeCadre_(c.objet, h) };
}
function _indeMailCv_(T, m) {
  var l = _indeBilan_(T, m.ref).cvManque, c = T.cfg.mails.cv; if (!l.length) return null;
  var h = "<p>Bonjour " + _indeH_(m.nom.split(" ")[0]) + ",</p><p>" + _indeH_(c.intro) + "</p>", g = [["À déposer dans le CRM et sur la CVthèque", function (e) { return !e.cvCrm && !e.cvSite; }], ["À déposer dans le CRM", function (e) { return !e.cvCrm && e.cvSite; }], ["À publier sur la CVthèque", function (e) { return e.cvCrm && !e.cvSite; }]];
  g.forEach(function (x) { var k = l.filter(x[1]); if (k.length) h += "<p><b>" + x[0] + " (" + k.length + ")</b><br>" + _indeNoms_(k) + "</p>"; });
  return { objet: c.objet, html: _indeCadre_(c.objet, h) };
}
function _indeMailAlternance_(cfg, eq, e, nom, type, avant, apres, resp) {
  var c = cfg.mails.alternance, m = eq.liste.filter(function (x) { return x.ref === resp; })[0];
  if (!INDE_ACTIF) return "Bêta : non envoyé";
  if (!c.actif || !m || !m.email || _indeAuj_() < cfg.debut) return "Non envoyé";
  var x = _indeMailAltContenu_(cfg, m, nom, e.classe, e.id, type, avant, apres);
  _indeEnvoyer_(m.email, x.objet, x.html); return "Envoyé à " + m.email;
}
function _indeMailAltContenu_(cfg, m, nom, classe, id, type, avant, apres) {
  var perte = type === "Perte", o = String(perte ? cfg.mails.alternance.objetPerte : cfg.mails.alternance.objetGain).replace("{etudiant}", nom);
  var t = perte ? "n'a plus d'alternance" + (avant ? " (précédemment chez " + avant + ")" : "") + ". Un échange de suivi par mois est à prévoir et son CV doit être présent dans le CRM et sur la CVthèque." : type === "Changement" ? "change d'entreprise" + (avant ? " : " + avant + " →" : " :") + " " + apres + ". Une visite en entreprise est à prévoir." : "a une alternance" + (apres ? " chez " + apres : "") + ". Une visite en entreprise est à prévoir.";
  return { objet: o, html: _indeCadre_(o, "<p>Bonjour " + _indeH_(m.nom.split(" ")[0]) + ",</p><p><b>" + _indeH_(nom) + "</b>" + (classe ? " (" + _indeH_(classe) + ")" : "") + " " + _indeH_(t) + '</p><p><a href="' + INDE_URL + "dossier.html?id=" + encodeURIComponent(id) + '" style="color:#1A4E8A;font-weight:bold">Ouvrir le dossier</a></p>') };
}
// Rapport hebdomadaire : semaine écoulée (du lundi au dimanche précédents)
function _indeMailRapport_(T) {
  var fin = _indePlus_(_indeLundi_(T.auj), -1), deb = _indePlus_(fin, -6), S = T.creations.filter(function (c) { return c.date >= deb && c.date <= fin; }), noms = {}, B = _indeBilan_(T, "");
  T.equipe.forEach(function (m) { noms[m.ref] = m.nom; });
  var cell = 'style="padding:6px 8px;border-bottom:1px solid #e2e8f0;text-align:left"', h = "<p>Semaine du " + _indeFr_(deb) + " au " + _indeFr_(fin) + ".</p>";
  h += '<table style="width:100%;border-collapse:collapse;font-size:14px">' + _indeLigne_("Préinscrits admis (dossier complet)", B.admis, B.nouveaux.length) + _indeLigne_("Questionnaires passés et notés", B.q, B.nouveaux.length) + _indeLigne_("Fiches de positionnement", B.fiche, B.nouveaux.length) + _indeLigne_("Rendez-vous physiques", B.entr, B.nouveaux.length) + _indeLigne_("Étudiants sans alternance formés (ateliers)", B.formes, B.sans.length)
    + _indeLigne_("Sans alternance suivis ce mois-ci", B.suivis, B.sans.length) + _indeLigne_("Alternants visités", B.visites, B.aVisiter.length) + _indeLigne_("CV présents (CRM et CVthèque)", B.cvDus.length - B.cvManque.length, B.cvDus.length) + _indeLigne_("Lycées contactés", B.lycContact, B.lycees.length) + "</table>";
  h += '<h3 style="color:#1A4E8A;font-size:16px;margin:22px 0 6px">Contacts d\'entreprises ajoutés par secteur</h3>';
  var g = {}; S.filter(function (c) { return c.ok; }).forEach(function (c) { (g[c.sect || "?"] = g[c.sect || "?"] || []).push(c); });
  var ordre = T.cfg.secteurs.filter(function (s) { return g[s.id]; }); if (g["?"]) ordre.push({ id: "?", nom: "Hors des secteurs définis" });
  h += ordre.length ? '<table style="width:100%;border-collapse:collapse;font-size:14px"><tr><th ' + cell + ">Secteur</th><th " + cell + ">Contacts</th><th " + cell + ">Ajoutés par</th></tr>" + ordre.map(function (s) {
    var p = {}; g[s.id].forEach(function (c) { var k = (noms[c.ref] || c.auteur) + (c.hors ? " (hors de son secteur)" : ""); p[k] = (p[k] || 0) + 1; });
    return "<tr><td " + cell + ">" + _indeH_(s.nom) + "</td><td " + cell + "><b>" + g[s.id].length + "</b></td><td " + cell + ">" + Object.keys(p).map(function (k) { return _indeH_(k) + " : " + p[k]; }).join("<br>") + "</td></tr>";
  }).join("") + "</table>" : "<p>Aucun contact validé cette semaine.</p>";
  var ko = S.filter(function (c) { return !c.ok; }); if (ko.length) h += "<p>" + ko.length + " ajout(s) non compté(s) : " + ko.filter(function (c) { return c.dbl; }).length + " doublon(s), " + ko.filter(function (c) { return !c.dbl && c.manque; }).length + " sans SIRET ou code postal, " + ko.filter(function (c) { return !c.dbl && !c.manque; }).length + " sans auteur connu.</p>";
  if (B.relancer.length) h += "<p><b>" + B.relancer.length + " étudiant(s) sans alternance et sans échange depuis plus de " + T.cfg.delaiSuivi + " jours.</b></p>";
  h += '<p><a href="' + INDE_URL + 'tableau_pilotage.html" style="color:#1A4E8A;font-weight:bold">Ouvrir le tableau de pilotage</a></p>';
  return { objet: "Rapport de pilotage — semaine du " + _indeFr_(deb), html: _indeCadre_("Rapport de pilotage", h) };
}
function _indeEcheance_(c, cle, now) {
  if (!c.actif) return false;
  var jour = _indeJour_(now), h = +Utilities.formatDate(now, "Europe/Paris", "H"), dow = +Utilities.formatDate(now, "Europe/Paris", "u"), dern = PropertiesService.getScriptProperties().getProperty("INDE_ENVOI_" + cle) || "";
  if (h < +c.heure || dern === jour) return false;
  if (c.freq === "quotidien") return dow <= 5;
  if (dow !== +c.jour) return false;
  if (c.freq === "quinzaine") return !dern || dern <= _indePlus_(jour, -13);
  if (c.freq === "mensuel") return +jour.slice(8) <= 7;
  return true;
}
function _indeMailsAuto_(ss) {
  var cfg = _indeCfg_(), now = new Date(), auj = _indeAuj_(), pr = PropertiesService.getScriptProperties(), T = null;
  if (auj <= cfg.debut) return;   // premier envoi : la semaine qui suit le début du suivi
  ["rapport", "membre", "cv"].forEach(function (k) {
    if (k !== "rapport" && !INDE_ACTIF) return;
    if (!_indeEcheance_(cfg.mails[k], k, now)) return;
    pr.setProperty("INDE_ENVOI_" + k, auj);   // posé avant l'envoi : jamais deux fois
    T = T || _indeTableau_(ss);
    if (k === "rapport") { var R = _indeMailRapport_(T); _indeEnvoyer_(INDE_MAITRE, R.objet, R.html); return; }
    cfg.membres.forEach(function (m) {
      var x = T.equipe.filter(function (q) { return q.ref === m.ref; })[0]; if (!x || m.mail === false) return;
      var M = k === "membre" ? _indeMailMembre_(T, { ref: m.ref, nom: x.nom, objectif: m.objectif }) : _indeMailCv_(T, { ref: m.ref, nom: x.nom });
      if (M) try { _indeEnvoyer_(x.email, M.objet, M.html); } catch (e) { _indeJournal_("Automatique", "Mail non envoyé", x.nom + " : " + e); }
    });
  });
}
function _indeApercu_(T, type, ref) {
  var x = T.equipe.filter(function (q) { return q.ref === ref; })[0] || T.equipe[0], m = T.cfg.membres.filter(function (q) { return x && q.ref === x.ref; })[0] || {}, M = { ref: x.ref, nom: x.nom, objectif: m.objectif };
  if (type === "rapport") return _indeMailRapport_(T);
  if (type === "cv") return _indeMailCv_(T, M) || { objet: "(aucun envoi)", html: "<p>Aucun CV manquant pour " + _indeH_(x.nom) + " : ce mail ne partirait pas.</p>" };
  if (type === "gain" || type === "perte") return _indeMailAltContenu_(T.cfg, M, "Prénom NOM", "Classe", "", type === "perte" ? "Perte" : "Gain", "Entreprise exemple", "Entreprise exemple");
  return _indeMailMembre_(T, M);
}

// ── Dossier étudiant ────────────────────────────────────────────────────────
function _indeDossier_(ss, id) {
  var cfg = _indeCfg_(), eq = _indeEquipe_(ss), e = _indeEtus_(ss, cfg).filter(function (x) { return x.id === id; })[0]; if (!e) throw new Error("Étudiant introuvable.");
  var s = _indeSuivis_()[id] || {}, auto = cfg.classes[_indeCleClasse_(e.classe, e.campus)] || e.ref;
  return { success: true, s: s, respAuto: auto, ficheUrl: _indeFiches_(ss)[id] || "", noteSur: cfg.noteSur, cvCrm: e.cvCrm, cvSite: e.cvSite, cvVieux: e.cvVieux, sit: e.sit, cvAt: e.cvAt, liAt: e.liAt, pre: e.pre, debut: cfg.debut, crea: e.crea,
    equipe: eq.liste.map(function (m) { return { ref: m.ref, nom: m.nom }; }), moi: "" };
}
function _indeDossierDrive_() {
  var pr = PropertiesService.getScriptProperties(), id = pr.getProperty("INDE_DRIVE");
  if (id) try { return DriveApp.getFolderById(id); } catch (e) {}
  var f = DriveApp.createFolder("CRM HECG — Questionnaires d'admission (privé)"); pr.setProperty("INDE_DRIVE", f.getId()); return f;
}
function _indeMajSuivi_(id, par, f) {
  return _indeVerrou_(function () { var s = _indeSuivis_()[id] || {}; f(s); _indePoser_("SUIVI", id, [id, JSON.stringify(s), _indeAuj_(), par]); return s; });
}

// ── Points d'entrée ─────────────────────────────────────────────────────────
function _indeAcces_(p, op) {
  if (String(p.emailAuteur || "").trim().toLowerCase() === INDE_MAITRE) return true;
  if (!String(p.roleAuteurValide || "") || p.roleAuteurValide === "Etudiant" || !String(p.refAuteur || "")) return false;
  var O = _indeOuvertPour_(p.refAuteur);
  if (op === "objectifs" || op === "notes") return O.obj;
  return O.saisie && /^(dossier|fichier|dossierSauver|upload|fichierSuppr|presCrm|lycees|lycee|lycAjout)$/.test(op);
}
// Ce qui est ouvert à un membre de l'équipe (réglages du pilotage), gardé en propriété pour ne pas relire le classeur à chaque page
function _indeOuvertPour_(ref) {
  var pr = PropertiesService.getScriptProperties(), o = _indeJson_(pr.getProperty("INDE_OUVERT") || "", null);
  if (!o || o.z === undefined) o = _indeOuvertMaj_(_indeCfg_());
  var membre = !!String(ref || "") && (!o.m.length || o.m.indexOf(String(ref)) !== -1), tit = Object.keys(o.sup).filter(function (t) { return t !== String(ref) && o.sup[t].indexOf(String(ref)) !== -1; });
  return { obj: !!(o.o || o.p) && (membre || !!tit.length), chiffres: !!o.o, perimetre: !!o.p, membre: membre, tit: tit, z: o.z, saisie: INDE_ACTIF || !!o.s };
}
function _indeOuvertMaj_(c) {
  var o = { z: Date.now(), o: c.ouvert.objectifs ? 1 : 0, p: c.ouvert.perimetre ? 1 : 0, sup: c.suppleants || {}, s: c.ouvert.saisie ? 1 : 0, m: c.membres.map(function (m) { return String(m.ref); }) };
  PropertiesService.getScriptProperties().setProperty("INDE_OUVERT", JSON.stringify(o)); return o;
}
// Portefeuille d'un seul membre : rien de ce qui concerne ses collègues n'est transmis
function _indeFiltre_(T, ref) {
  var sec = {}, ids = {}, ent = {}, mien = function (x) { return x.ref === ref; }; T.secteurs.forEach(function (s) { if (s.resp === ref) sec[s.id] = 1; });
  var pl = T.placements.filter(mien), cr = T.creations.filter(mien), dem = T.demarches.filter(mien); pl.forEach(function (p) { ids[p.id] = 1; });
  var etus = T.etus.filter(function (e) { return e.resp === ref || e.rv === ref || ids[e.id] || (e.sit === "alt" && e.entR === ref); });
  etus.forEach(function (e) { if (e.idEnt) ent[e.idEnt.toUpperCase()] = 1; }); cr.forEach(function (c) { ent[c.idEnt.toUpperCase()] = 1; }); dem.forEach(function (d) { ent[d.ent] = 1; });
  var cl = {}; Object.keys(T.cfg.classes).forEach(function (k) { if (T.cfg.classes[k] === ref) cl[k] = ref; });
  return { success: true, moi: ref, perim: _indePerim_(T, ref), auj: T.auj, anneeRdv: T.anneeRdv, releve: T.releve, saisie: _indeOuvertPour_(ref).saisie,
    cfg: { debut: T.cfg.debut, delaiSuivi: T.cfg.delaiSuivi, classes: cl, membres: T.cfg.membres.filter(mien), secteurs: T.secteurs.map(function (s) { return { id: s.id, nom: s.nom, resp: s.resp === ref ? ref : "" }; }) },
    equipe: T.equipe.map(function (m) { return { ref: m.ref, nom: m.nom }; }), etus: etus, ents: T.ents.filter(function (e) { return e[6] === ref || ent[String(e[0]).toUpperCase()]; }), demarches: dem, creations: cr, placements: pl,
    mvts: T.mvts.filter(function (m) { return m.resp === ref; }), lycees: T.lycees.filter(function (l) { return l.resp === ref; }),
    histo: T.histo.map(function (h) { var m = {}; if (h.m[ref]) m[ref] = h.m[ref]; return { d: h.d, m: m }; }) };
}
// Rappel du périmètre affiché dans « Objectifs »
function _indePerim_(T, ref) {
  var cl = {}, nom = {}; T.equipe.forEach(function (m) { nom[m.ref] = m.nom; });
  var E = T.etus.filter(function (e) { return e.resp === ref; }); E.forEach(function (e) { var k = e.classe + (e.campus === "HECG_AIX" ? " (Aix)" : ""); cl[k] = (cl[k] || 0) + 1; });
  var P = T.ents.filter(function (e) { return e[6] === ref; }), L = T.lycees.filter(function (l) { return l.resp === ref; });
  var dg = function (d, qui) { return { t: INDE_DELEG_TYPES[d.t], lib: d.lib, qui: nom[qui] || (qui ? qui : "Sans responsable"), fin: d.fin }; }, ok = T.delegs.filter(function (d) { return d.ok; });
  return { etus: E.length, pre: E.filter(function (e) { return e.pre; }).length, ents: P.length, lycees: L.length, visites: T.etus.filter(function (e) { return e.aVis && e.rv === ref; }).length,
    classes: Object.keys(cl).sort().map(function (k) { return { n: k, nb: cl[k] }; }),
    secteurs: T.secteurs.filter(function (s) { return s.resp === ref; }).map(function (s) { return { n: s.nom, cps: s.cps, ents: P.filter(function (e) { return e[4] === s.id; }).length, lyc: L.filter(function (l) { return l.sect === s.id; }).length }; }),
    recu: ok.filter(function (d) { return d.a === ref; }).map(function (d) { return dg(d, d.de); }), confie: ok.filter(function (d) { return d.de === ref; }).map(function (d) { return dg(d, d.a); }),
    sup: ((T.cfg.suppleants || {})[ref] || []).map(function (r) { return nom[r] || r; }) };
}
// Onglet « Objectifs » : son portefeuille, ou celui d'un collègue dont on est suppléant ; seul ce qui est affiché est transmis
function _indeObjectifs_(ss, moi, pour) {
  var O = _indeOuvertPour_(moi), ref = pour && pour !== moi ? pour : (O.membre || !O.tit.length ? moi : O.tit[0]);
  if (ref !== moi && O.tit.indexOf(ref) === -1) throw new Error("Vous n'êtes pas suppléant de ce portefeuille.");
  var T = _indeTableau_(ss), F = _indeFiltre_(T, ref), nom = {}; T.equipe.forEach(function (m) { nom[m.ref] = m.nom; });
  _indePerimetre_(ss, ref, F);
  var tete = { success: true, moi: ref, auj: F.auj, voir: { objectifs: O.chiffres, perimetre: O.perimetre }, suppleance: ref !== moi,
    choix: (O.membre || !O.tit.length ? [moi] : []).concat(O.tit).map(function (r) { return { ref: r, nom: nom[r] || r, moi: r === moi }; }), saisie: O.saisie };
  if (!O.chiffres) { tete.perim = F.perim; tete.equipe = []; return tete; }
  Object.keys(tete).forEach(function (k) { F[k] = tete[k]; });
  if (!O.perimetre) delete F.perim;
  return F;
}
// Fiches consultables depuis « Objectifs » : seulement celles du portefeuille du membre (liste gardée 1 h)
function _indePerimetre_(ss, ref, F) {
  var ca = CacheService.getScriptCache(), k = "inde_perim_" + _indeOuvertPour_(ref).z + "_" + ref, v = F ? null : ca.get(k);
  if (v) return v;
  F = F || _indeFiltre_(_indeTableau_(ss), ref);
  v = "|" + F.etus.map(function (e) { return e.id; }).concat(F.ents.map(function (e) { return e[0]; })).join("|").toUpperCase() + "|";
  try { ca.put(k, v, 3600); } catch (e) {}
  return v;
}
function _indeFichePermise_(ss, moi, id) {
  var O = _indeOuvertPour_(moi); if (!O.chiffres || !id) return false;
  return (O.membre ? [moi] : []).concat(O.tit).some(function (r) { return _indePerimetre_(ss, r).indexOf("|" + id + "|") !== -1; });
}
// Délégations, suppléants et affichage : enregistrés à part des autres réglages
function _indeEquipeCfg_(p, op, par, ss) {
  var c = _indeCfg_(), eq = _indeEquipe_(ss), existe = function (r) { return eq.liste.some(function (m) { return m.ref === r; }); }, note = "";
  if (op === "ouvrir") {
    if (!/^(objectifs|perimetre|saisie)$/.test(String(p.cle))) throw new Error("Réglage inconnu.");
    c.ouvert[p.cle] = String(p.val) === "1"; note = p.cle + " : " + (c.ouvert[p.cle] ? "affiché" : "masqué");
  } else if (op === "suppleants") {
    var t = String(p.ref || ""), l = _indeJson_(p.liste, []); if (!existe(t)) throw new Error("Membre introuvable.");
    l = l.map(String).filter(function (r, i) { return r !== t && existe(r) && l.indexOf(r) === i; });
    if (l.length) c.suppleants[t] = l; else delete c.suppleants[t]; note = "Suppléants de " + t + " : " + (l.join(", ") || "aucun");
  } else if (op === "deleguer") {
    var d = _indeJson_(p.d, {}), els = (d.els || []).map(String).filter(Boolean), de = String(d.de || ""), a = String(d.a || ""), fin = _indeJour_(d.fin);
    if (!INDE_DELEG_TYPES[d.t] || !els.length) throw new Error("Choisissez au moins un élément à confier.");
    if (!existe(a)) throw new Error("Choisissez la personne à qui confier."); if (a === de) throw new Error("Choisissez deux personnes différentes.");
    if (fin && fin < _indeAuj_()) throw new Error("La date de fin est déjà passée.");
    c.delegations = c.delegations.filter(function (x) { return !(x.t === d.t && els.indexOf(String(x.el)) !== -1); });
    els.forEach(function (e, i) { c.delegations.push({ id: "D" + Date.now() + "_" + i, t: d.t, el: e, de: de, a: a, fin: fin || "", le: _indeAuj_() }); });
    note = els.length + " " + d.t + " de " + (de || "sans responsable") + " à " + a + (fin ? " jusqu'au " + fin : "");
  } else {
    var n = c.delegations.length; c.delegations = c.delegations.filter(function (x) { return x.id !== String(p.id || ""); });
    if (n === c.delegations.length) throw new Error("Cette délégation n'existe plus."); note = "Délégation reprise";
  }
  _indeSauverCfg_(c, par); _indeJournal_(par, "Équipe", note); return c;
}
function handleGetInde_(p, ss) {
  var op = String(p.op || "");
  if (!_indeAcces_(p, op)) return createJsonResponse_({ success: false, message: "Accès refusé." });
  try {
    if (op === "tableau") return createJsonResponse_(_indeTableau_(ss));
    if (op === "lycees") return createJsonResponse_(_indePageLycees_(ss));
    if (op === "objectifs") return createJsonResponse_(_indeObjectifs_(ss, String(p.refAuteur || ""), String(p.pour || "")));
    if (op === "notes" && String(p.emailAuteur || "").trim().toLowerCase() !== INDE_MAITRE && !_indeFichePermise_(ss, String(p.refAuteur || ""), String(p.id || "").trim().toUpperCase())) throw new Error("Cette fiche n'est pas dans votre portefeuille.");
    if (op === "notes") return createJsonResponse_(_indeNotes_(ss, String(p.type || ""), String(p.id || "")));
    if (op === "dossier") return createJsonResponse_(_indeDossier_(ss, String(p.idEtu || "")));
    if (op === "apercu") { var M = _indeApercu_(_indeTableau_(ss), String(p.type || ""), String(p.ref || "")); return createJsonResponse_({ success: true, objet: M.objet, html: M.html }); }
    if (op === "fichier") {
      var s = _indeSuivis_()[String(p.idEtu || "")] || {}, f = (s.fichiers || []).filter(function (x) { return x.id === String(p.fichier || ""); })[0];
      if (!f) throw new Error("Fichier introuvable.");
      var b = DriveApp.getFileById(f.id).getBlob();
      return createJsonResponse_({ success: true, nom: f.nom, type: b.getContentType(), b64: Utilities.base64Encode(b.getBytes()) });
    }
    return createJsonResponse_({ success: false, message: "Opération inconnue." });
  } catch (e) { return createJsonResponse_({ success: false, message: String(e.message || e) }); }
}
function handleInde_(p, ss) {
  var op = String(p.op || ""), par = String(p.nomAuteur || p.emailAuteur || ""), id = String(p.idEtu || "").trim();
  if (!_indeAcces_(p, op)) return createJsonResponse_({ success: false, message: "Accès refusé." });
  try {
    if (op === "config") { var c = _indeJson_(p.config, null); _indeVerrou_(function () { var av = _indeCfg_(); if (c) { c.ouvert = av.ouvert; c.delegations = av.delegations; c.suppleants = av.suppleants; } _indeSauverCfg_(c, par); }); _indeJournal_(par, "Réglages", c.membres.length + " membre(s), " + c.secteurs.length + " secteur(s)"); return createJsonResponse_({ success: true }); }
    if (/^(ouvrir|suppleants|deleguer|delegSuppr)$/.test(op)) { var ce; _indeVerrou_(function () { ce = _indeEquipeCfg_(p, op, par, ss); }); return createJsonResponse_({ success: true, ouvert: ce.ouvert }); }
    if (op === "releve") { var R = _indeReleve_(ss); return createJsonResponse_({ success: true, r: R }); }
    if (op === "lycImport") { var L = _indeImportLycees_(par); _indeJournal_(par, "Lycées", "Import : " + L.nouveaux + " nouveau(x)"); return createJsonResponse_({ success: true, r: L }); }
    if (op === "testMail") { var M = _indeApercu_(_indeTableau_(ss), String(p.type || ""), String(p.ref || "")); _indeEnvoyer_(INDE_MAITRE, "[TEST] " + M.objet, M.html); return createJsonResponse_({ success: true }); }
    if (op === "lycee") {
      var uai = String(p.uai || ""), s = _indeJson_(p.suivi, null); if (!s) throw new Error("Données manquantes.");
      _indeVerrou_(function () {
        var l = _indeLire_("LYCEES").filter(function (r) { return String(r[0]) === uai; })[0]; if (!l) throw new Error("Lycée introuvable.");
        s.notes = _indeJson_(l[2], {}).notes || [];
        var canal = /^(physique|mail|tel)$/.test(s.noteCanal) ? s.noteCanal : "", jn = _indeJour_(s.noteDate) || _indeAuj_(); if (jn > _indeAuj_()) throw new Error("La date de l'échange est dans le futur.");
        if (String(s.note || "").trim() || canal) s.notes.push({ d: jn, a: par, r: String(p.refAuteur || ""), t: String(s.note || "").trim().slice(0, 2000), c: canal });
        delete s.note; delete s.noteCanal; delete s.noteDate;
        if (canal && (!s.etat || s.etat === "À contacter")) s.etat = "Contacté";
        if (s.etat === "Présentation obtenue") { if (!_indeJour_(s.datePres)) throw new Error("Indiquez la date de la présentation."); if (!/^(physique|mail|tel)$/.test(s.canal)) throw new Error("Indiquez comment la présentation a été obtenue."); } else { s.datePres = ""; s.canal = ""; }
        _indePoser_("LYCEES", uai, [uai, l[1], JSON.stringify(s), _indeAuj_(), par]);
      });
      _indeJournal_(par, "Lycées", uai + " : " + (s.etat || "")); return createJsonResponse_({ success: true, suivi: s });
    }
    if (op === "lycAjout") {
      var nl = _indeJson_(p.lycee, {}), cpl = String(nl.cp || "").replace(/\D/g, ""); if (!String(nl.nom || "").trim() || cpl.length !== 5 || !String(nl.ville || "").trim()) throw new Error("Nom, code postal et ville sont obligatoires.");
      var fl = { cpGeo: "", siret: "", manuel: 1 }; ["nom", "type", "adresse", "ville", "tel", "mail", "web", "voies"].forEach(function (k) { fl[k] = String(nl[k] || "").trim().slice(0, 200); }); fl.cp = cpl;
      var cle = _indeVerrou_(function () {
        if (_indeLire_("LYCEES").some(function (r) { var g = _indeJson_(r[1], {}); return _indeN_(g.nom) === _indeN_(fl.nom) && (g.cp === cpl || g.cpGeo === cpl); })) throw new Error("Ce lycée existe déjà.");
        var c = "LYC" + Date.now(); _indePoser_("LYCEES", c, [c, JSON.stringify(fl), "{}", _indeAuj_(), par]); return c;
      });
      _indeJournal_(par, "Lycées", "Ajout : " + fl.nom); return createJsonResponse_({ success: true, uai: cle });
    }
    if (!id) throw new Error("Étudiant manquant.");
    if (op === "presCrm") { var pc = _indeMajSuivi_(id, par, function (s) { s.presCrm = String(p.fait) === "1" ? (_indeJour_(p.date) || _indeAuj_()) : ""; s.presCrmPar = s.presCrm ? par : ""; }); _indeJournal_(par, "Présentation du CRM", id); return createJsonResponse_({ success: true, date: pc.presCrm }); }
    if (op === "dossierSauver") {
      var x = _indeJson_(p.donnees, {}), n = x.note === "" || x.note == null ? "" : Number(String(x.note).replace(",", ".")), sur = Math.max(1, +x.sur || 20);
      if (n !== "" && !(n >= 0 && n <= sur)) throw new Error("La note doit être comprise entre 0 et " + sur + ".");
      if (x.entretien && x.entretien > _indeAuj_()) throw new Error("La date de l'entretien est dans le futur.");
      var r = _indeMajSuivi_(id, par, function (s) {
        if (n !== s.note) { s.noteLe = _indeAuj_(); s.notePar = par; }
        s.note = n; s.sur = sur; s.entretien = _indeJour_(x.entretien); s.entretienPar = s.entretien ? String(x.entretienPar || par) : "";
        s.fiche = { etat: /^(faite|afaire)$/.test(x.fiche) ? x.fiche : "", le: _indeAuj_(), par: par };
        if (x.presCrm !== undefined) { s.presCrm = _indeJour_(x.presCrm); s.presCrmPar = s.presCrm ? par : ""; }
        s.resp = String(x.resp || ""); s.dispense = !!x.dispense; s.motifDispense = String(x.motifDispense || "").slice(0, 300);
      });
      _indeJournal_(par, "Dossier étudiant", id); return createJsonResponse_({ success: true, s: r });
    }
    if (op === "upload") {
      if (!p.base64Data || !p.fileName) throw new Error("Fichier manquant.");
      var nom = String(p.fileName).replace(/[\\\/]/g, "-").slice(0, 150), fi = _indeDossierDrive_().createFile(Utilities.newBlob(Utilities.base64Decode(p.base64Data), String(p.mimeType || "application/octet-stream"), id + " — " + nom));
      var r2 = _indeMajSuivi_(id, par, function (s) { s.fichiers = (s.fichiers || []).concat([{ id: fi.getId(), nom: nom, le: _indeAuj_(), par: par }]); });
      _indeJournal_(par, "Questionnaire déposé", id + " — " + nom); return createJsonResponse_({ success: true, s: r2 });
    }
    if (op === "fichierSuppr") {
      var ok = false, r3 = _indeMajSuivi_(id, par, function (s) { s.fichiers = (s.fichiers || []).filter(function (f) { if (f.id === String(p.fichier)) { ok = true; return false; } return true; }); });
      if (ok) try { DriveApp.getFileById(String(p.fichier)).setTrashed(true); } catch (eT) {}   // corbeille Drive : récupérable 30 jours
      _indeJournal_(par, "Questionnaire retiré", id); return createJsonResponse_({ success: true, s: r3 });
    }
    return createJsonResponse_({ success: false, message: "Opération inconnue." });
  } catch (e) { return createJsonResponse_({ success: false, message: String(e.message || e) }); }
}

// ── Branchements dans le CRM, sans effet tant que INDE_ACTIF est faux ───────
var _INDE_CLASSES_ = null;
function _indeReferent_(classe, campus) {   // appelé par _referentPourClasse_ (positionnement.gs)
  if (!INDE_ACTIF) return "";
  try { _INDE_CLASSES_ = _INDE_CLASSES_ || _indeCfg_().classes; return _INDE_CLASSES_[_indeCleClasse_(classe, campus)] || ""; } catch (e) { return ""; }
}
function _indeRefusEntreprise_(p) {   // appelé par handleAddPartner (code.gs) : SIRET + code postal obligatoires, pas de doublon de SIRET
  if (!INDE_ACTIF || String(p.id_entreprise || "").trim()) return "";
  var s = _siretNorm_(p.siret), cp = String(p.cp || "").replace(/\D/g, "");
  if (!s) return "Le SIRET (14 chiffres) est obligatoire pour créer une entreprise.";
  if (cp.length !== 5) return "Le code postal est obligatoire pour créer une entreprise.";
  var E = _indeEnts_(SpreadsheetApp.openById(INDE_CRM)).ents, k = Object.keys(E).filter(function (x) { return E[x].siret === s; })[0];
  return k ? "Cette entreprise existe déjà dans le CRM : « " + E[k].nom + " ». Ajoutez votre contact dans sa fiche." : "";
}

// ── Bascule unique demandée le 30/12/2026 : tous les PRÉINSCRIT deviennent INSCRIT ──
// (les préinscrits créés ensuite sont les admis de la prochaine session). Sauvegarde : feuille BASCULE_PREINSCRITS du classeur privé.
function _indeBasculePreinscrits_(ss) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var pr = PropertiesService.getScriptProperties(); if (pr.getProperty("INDE_BASCULE_PRE")) return;
    var ws = getSheetSafe_(ss, "ETUDIANTS"), d = ws.getDataRange().getValues(), l = [], a1 = [], auj = _indeAuj_();
    for (var i = 1; i < d.length; i++) if (String(d[i][0]).trim() && /^pre ?inscrit$/.test(_indeN_(d[i][20]))) { l.push([String(d[i][0]), String(d[i][2]), String(d[i][3]), String(d[i][14]), String(d[i][20]), auj]); a1.push("U" + (i + 1)); }
    if (l.length) {
      var P = _indeSs_(), wb = P.getSheetByName("BASCULE_PREINSCRITS") || P.insertSheet("BASCULE_PREINSCRITS"), n = wb.getLastRow();
      if (!n) { wb.appendRow(["ID étudiant", "Nom", "Prénom", "Classe", "Ancienne typologie", "Bascule le"]); n = 1; }
      wb.getRange(n + 1, 1, l.length, 6).setNumberFormat("@").setValues(l); SpreadsheetApp.flush();   // sauvegarde AVANT modification
      ws.getRangeList(a1).setValue("INSCRIT"); SpreadsheetApp.flush();
    }
    pr.setProperty("INDE_BASCULE_PRE", auj + "|" + l.length);
    logAction_("m.mokhtari@hecg.fr", "Administrateur", "Modification", "Étudiants — typologie", "BASCULE", l.length + " préinscrit(s) passé(s) en inscrit(s) (nouvelle session)");
    console.log("Bascule préinscrits : " + l.length + " passé(s) en INSCRIT");
    try { bumpDataVersion_(); } catch (e) {}
  } finally { lock.releaseLock(); }
}
