/* ═══════════ CABINETS COMPTABLES (import SIRENE, 18/12/2026) ═══════════
   Import dans la base Entreprises (feuille Partenariat) de tous les cabinets comptables actifs
   (NAF 69.20Z) à 20 km de Marseille. L'annuaire recherche-entreprises refuse les serveurs Google :
   le navigateur (partenaires.html › Configuration avancée) l'interroge et transmet les établissements ;
   ici : dédoublonnage (SIRET, puis SIREN + code postal, puis nom + code postal), simulation, écriture.
   Les entreprises déjà présentes ne sont pas recréées : elles reçoivent seulement l'étiquette « Activité ».
   Colonnes ajoutées (créées si absentes) : Activité | Source | Effectif | Opposition prospection. */

var CAB_ACTIVITE = "Cabinet comptable (69.20Z)";
var CAB_COLS = ["Activité", "Source", "Effectif", "Opposition prospection", "Ordre des experts-comptables"];
// « Ordre des experts-comptables » = Oui quand l'établissement applique la convention collective IDCC 0787
// (cabinets d'experts-comptables et de commissaires aux comptes, déclarée en DSN) : cabinets inscrits à l'Ordre.
var CAB_EFFECTIFS = { NN: "Sans salarié", "00": "0 salarié", "01": "1-2 salariés", "02": "3-5 salariés", "03": "6-9 salariés", "11": "10-19 salariés",
  "12": "20-49 salariés", "21": "50-99 salariés", "22": "100-199 salariés", "31": "200-249 salariés", "32": "250-499 salariés",
  "41": "500-999 salariés", "42": "1 000-1 999 salariés", "51": "2 000-4 999 salariés", "52": "5 000-9 999 salariés", "53": "10 000+ salariés" };

function _cabNomNorm_(s) {
  return String(s || "").normalize("NFD").replace(/[̀-ͯ]/g, "").toUpperCase()
    .replace(/\b(SARL|SAS|SASU|EURL|SA|SELARL|SELAS|SELAFA|SCP|SNC|EI|EIRL|SOCIETE|STE|CABINET|EXPERTISE|EXPERTS?|COMPTABLES?|COMPTABILITE|ET|DE|DU|DES|LA|LE|LES|L)\b/g, " ")
    .replace(/[^A-Z0-9]+/g, " ").trim();
}
function _cabTitre_(s) {
  return String(s || "").toLowerCase().replace(/(^|[\s\-'’])([a-zà-ÿ])/g, function (m, a, b) { return a + b.toUpperCase(); })
    .replace(/\b(De|Du|Des|La|Le|Les|Et|D|L|Sur|En|Aux?)\b/g, function (m) { return m.toLowerCase(); })
    .replace(/^([a-zà-ÿ])/, function (m) { return m.toUpperCase(); });
}
// Colonnes (0-based) des en-têtes demandés ; crée ceux qui manquent
function _cabCols_(ws) {
  var h = ws.getRange(1, 1, 1, ws.getLastColumn()).getValues()[0].map(function (x) { return String(x || "").trim(); });
  var res = {};
  CAB_COLS.forEach(function (nom) {
    var i = h.indexOf(nom);
    if (i === -1) { i = h.length; h.push(nom); ws.getRange(1, i + 1).setValue(nom); }
    res[nom] = i;
  });
  return res;
}

/** { cabinets: [...], simulation: bool } — réservé aux administrateurs */
function handleImportCabinets_(p, ss) {
  var isAdmin = String(p.roleAuteurValide || "") === "Administrateur" || PARAM_MASTER_EMAILS.indexOf(String(p.emailAuteur || "").toLowerCase()) !== -1;
  if (!isAdmin) return createJsonResponse_({ success: false, message: "Réservé aux administrateurs." });
  var cabs = Array.isArray(p.cabinets) ? p.cabinets : [];
  if (!cabs.length) return createJsonResponse_({ success: false, message: "Aucun cabinet reçu." });
  var lock = LockService.getScriptLock();
  try {
    if (!p.simulation) lock.waitLock(30000);
    var ws = getSheetSafe_(ss, "Partenariat");
    var adrC = _adrCols_(ws), cc = p.simulation ? null : _cabCols_(ws);
    var data = ws.getDataRange().getValues(), H = data[0].map(function (x) { return String(x || "").trim(); });
    var cAct = H.indexOf("Activité");
    // Index des entreprises existantes
    var parSiret = {}, parSirenCp = {}, parNomCp = {}, lignesEnt = {}, dejaTag = {};
    var cOrdre = H.indexOf("Ordre des experts-comptables");
    for (var i = 1; i < data.length; i++) {
      var id = String(data[i][1] || "").trim(); if (!id) continue;
      (lignesEnt[id] = lignesEnt[id] || []).push(i);
      var a = _adrDeLigne_(data[i], _adrColsLecture_(data[0]));
      var cp = String(a.cp || "").trim();
      if (a.siret) { parSiret[a.siret] = id; parSirenCp[a.siret.slice(0, 9) + "|" + cp] = id; }
      var nn = _cabNomNorm_(data[i][2]); if (nn) parNomCp[nn + "|" + cp] = id;
      if (cAct >= 0 && /comptable/i.test(String(data[i][cAct] || ""))) dejaTag[id] = true;
    }
    var nouveaux = [], existants = {}, vus = {}, ignores = 0, now = new Date();
    cabs.forEach(function (c) {
      var siret = String(c.siret || "").replace(/\D/g, "");
      if (siret.length !== 14 || vus[siret]) { ignores++; return; }
      vus[siret] = 1;
      var cp = String(c.cp || "").trim();
      var idEx = parSiret[siret] || parSirenCp[siret.slice(0, 9) + "|" + cp] || parNomCp[_cabNomNorm_(c.nom) + "|" + cp];
      if (idEx) { existants[idEx] = existants[idEx] || c; return; }
      nouveaux.push(c);
    });
    var ordreManquant = function (id) { return existants[id].ordre && (cOrdre < 0 || String(data[lignesEnt[id][0]][cOrdre] || "") !== "Oui"); };
    var idsExistants = Object.keys(existants), aTagger = idsExistants.filter(function (id) { return !dejaTag[id] || ordreManquant(id); });
    var resume = { recus: cabs.length, nouveaux: nouveaux.length, dejaPresents: idsExistants.length, etiquetes: aTagger.length, ignores: ignores,
      exemplesPresents: idsExistants.slice(0, 15).map(function (id) { return String(data[lignesEnt[id][0]][2]) + " (" + id + ")"; }),
      opposition: nouveaux.filter(function (c) { return c.opposition; }).length,
      ordre: nouveaux.filter(function (c) { return c.ordre; }).length + idsExistants.filter(function (id) { return existants[id].ordre; }).length };
    if (p.simulation) return createJsonResponse_(Object.assign({ success: true, simulation: true }, resume));

    // 1. Étiquette sur les entreprises déjà présentes (toutes leurs lignes)
    aTagger.forEach(function (id) {
      var c = existants[id];
      lignesEnt[id].forEach(function (r) {
        ws.getRange(r + 1, cc["Activité"] + 1).setValue(CAB_ACTIVITE);
        if (c.ordre) ws.getRange(r + 1, cc["Ordre des experts-comptables"] + 1).setValue("Oui");
        if (c.effectif && CAB_EFFECTIFS[c.effectif]) ws.getRange(r + 1, cc["Effectif"] + 1).setValue(CAB_EFFECTIFS[c.effectif]);
      });
    });
    // 2. Nouvelles entreprises : une ligne sans interlocuteur, adresse SIRENE géolocalisée
    var largeur = ws.getLastColumn(), hdr = ws.getRange(1, 1, 1, largeur).getValues()[0].map(function (x) { return String(x || "").trim(); });
    var cDate = hdr.indexOf(DATE_CREATION_HEADER);
    var rows = nouveaux.map(function (c) {
      var r = []; for (var k = 0; k < largeur; k++) r.push("");
      r[0] = ""; r[1] = "ENTC" + String(c.siret).replace(/\D/g, ""); r[2] = c.nom;
      r[10] = c.adresse || ""; r[11] = c.cp || ""; r[12] = c.ville || "";
      if (adrC.complement >= 0) r[adrC.complement] = c.complement || "";
      if (adrC.lat >= 0) r[adrC.lat] = Number(c.lat) || "";
      if (adrC.lon >= 0) r[adrC.lon] = Number(c.lon) || "";
      if (adrC.statut >= 0) r[adrC.statut] = "SIRENE";
      if (adrC.siret >= 0) r[adrC.siret] = "'" + String(c.siret).replace(/\D/g, "");
      if (cDate >= 0) r[cDate] = now;
      r[cc["Activité"]] = CAB_ACTIVITE;
      r[cc["Source"]] = "Import SIRENE " + Utilities.formatDate(now, Session.getScriptTimeZone(), "dd/MM/yyyy");
      r[cc["Effectif"]] = CAB_EFFECTIFS[c.effectif] || "";
      r[cc["Opposition prospection"]] = c.opposition ? "Oui" : "";
      r[cc["Ordre des experts-comptables"]] = c.ordre ? "Oui" : "";
      return r;
    });
    if (rows.length) ws.getRange(ws.getLastRow() + 1, 1, rows.length, largeur).setValues(rows);
    _invalidatePartnersCache_();
    logAction_(p.nomAuteur || p.emailAuteur, p.roleAuteurValide, "Import", "Entreprises — Import cabinets comptables", "",
      rows.length + " cabinet(s) créé(s), " + idsExistants.length + " déjà présent(s) dont " + aTagger.length + " étiqueté(s) « Cabinet comptable », " +
      resume.ordre + " inscrit(s) à l'Ordre (IDCC 787), " + resume.opposition + " avec opposition à la prospection (SIRENE) — source SIRENE 69.20Z, 20 km autour de Marseille");
    return createJsonResponse_(Object.assign({ success: true }, resume));
  } catch (e) { return createJsonResponse_({ success: false, message: String(e.message || e) }); }
  finally { try { lock.releaseLock(); } catch (eL) {} }
}

// Itinéraire de démarchage (dossier étudiant) : simple traçage
function handleItineraireCabinets_(p, ss) {
  logAction_(p.nomAuteur || p.emailAuteur || "?", p.roleAuteurValide || "", "Consultation", "Dossier étudiant — Itinéraire de démarchage",
    String(p.targetId || p.refAuteur || ""), "Itinéraire depuis " + String(p.cp || "?") + " : " + String(p.nb || 0) + " cabinet(s), " + String(p.mode || "") + ", " + String(p.km || "?") + " km");
  return createJsonResponse_({ success: true });
}
// ── Fiches HECG créées depuis la liste INSEE des secteurs (partenaires.html, annuaire-liste.js) ──
// { entreprises: [{ siret, nom, adresse, cp, ville, lat, lon, naf, activite, effectif }] } : une ligne sans interlocuteur par
// entreprise absente de la base ; les autres sont retrouvées (SIRET, SIREN + code postal, nom + code postal). ids : { siret: id }.
function handleImportInsee_(p, ss) {
  var L = (Array.isArray(p.entreprises) ? p.entreprises : []).filter(function (c) { return /^\d{14}$/.test(String((c || {}).siret || "")) && String(c.nom || "").trim() && /^\d{5}$/.test(String(c.cp || "")); });
  var admin = String(p.roleAuteurValide || "") === "Administrateur" || PARAM_MASTER_EMAILS.indexOf(String(p.emailAuteur || "").toLowerCase()) !== -1, max = admin ? 500 : 50;
  if (!L.length) return createJsonResponse_({ success: false, message: "Aucune entreprise reçue." });
  if (L.length > max) return createJsonResponse_({ success: false, message: "Au plus " + max + " fiches à la fois." });
  var lock = LockService.getScriptLock(), pris = false;
  try {
    lock.waitLock(20000); pris = true;
    var ws = getSheetSafe_(ss, "Partenariat"), adrC = _adrCols_(ws), cc = _cabCols_(ws), data = ws.getDataRange().getValues(), H = data[0].map(function (x) { return String(x || "").trim(); }), lec = _adrColsLecture_(data[0]);
    var parSiret = {}, parSirenCp = {}, parNomCp = {}, ids = {}, rows = [], now = new Date(), cDate = H.indexOf(DATE_CREATION_HEADER), largeur = Math.max(ws.getLastColumn(), H.length);
    for (var i = 1; i < data.length; i++) {
      var id = String(data[i][1] || "").trim(); if (!id) continue;
      var a = _adrDeLigne_(data[i], lec), cp = String(a.cp || "").trim(), nn = _cabNomNorm_(data[i][2]);
      if (a.siret) { parSiret[a.siret] = id; parSirenCp[String(a.siret).slice(0, 9) + "|" + cp] = id; } else if (nn) parNomCp[nn + "|" + cp] = id;
    }
    var sur = function (s, n) { s = String(s || "").trim().slice(0, n || 150); return /^[=+\-@]/.test(s) ? "'" + s : s; };   // jamais interprété comme une formule
    L.forEach(function (c) {
      var ex = ids[c.siret] || parSiret[c.siret] || parSirenCp[c.siret.slice(0, 9) + "|" + c.cp] || parNomCp[_cabNomNorm_(c.nom) + "|" + c.cp]; if (ex) { ids[c.siret] = ex; return; }
      var r = []; for (var k = 0; k < largeur; k++) r.push("");
      r[1] = "ENTC" + c.siret; r[2] = sur(c.nom); r[10] = sur(c.adresse); r[11] = String(c.cp); r[12] = sur(c.ville);
      if (adrC.lat >= 0) r[adrC.lat] = Number(c.lat) || ""; if (adrC.lon >= 0) r[adrC.lon] = Number(c.lon) || "";
      if (adrC.statut >= 0) r[adrC.statut] = "SIRENE"; if (adrC.siret >= 0) r[adrC.siret] = "'" + c.siret; if (cDate >= 0) r[cDate] = now;
      r[cc["Activité"]] = /^69\.?20/.test(String(c.naf || "")) ? CAB_ACTIVITE : sur(c.activite, 80); r[cc["Source"]] = "INSEE " + Utilities.formatDate(now, Session.getScriptTimeZone(), "dd/MM/yyyy"); r[cc["Effectif"]] = CAB_EFFECTIFS[c.effectif] || "";
      rows.push(r); ids[c.siret] = r[1];
    });
    if (rows.length) {
      ws.getRange(ws.getLastRow() + 1, 1, rows.length, largeur).setValues(rows); _invalidatePartnersCache_();
      logAction_(p.nomAuteur || p.emailAuteur, p.roleAuteurValide, "Création", "Entreprises — Fiches depuis la liste INSEE", rows.length === 1 ? rows[0][1] : "", rows.length + " fiche(s) créée(s) : " + rows.slice(0, 10).map(function (r) { return r[2]; }).join(", ") + (rows.length > 10 ? "…" : ""));
    }
    return createJsonResponse_({ success: true, crees: rows.length, presents: L.length - rows.length, ids: ids });
  } catch (e) { return createJsonResponse_({ success: false, message: String(e.message || e) }); }
  finally { if (pris) lock.releaseLock(); }
}
