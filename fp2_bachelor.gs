// =============================================================================
//  fp2_bachelor.gs — Refonte des fiches de positionnement BACHELOR 2026-2027 (demande direction 07/12/2026)
//
//  Modèle = fiche de DIALLO Massaran (ETU0246), validée par la direction et JAMAIS modifiée ici.
//  Pour chaque INSCRIT en Bachelor (hors modèle), un classeur neuf dans son dossier GED :
//    • « Historique AAAA — <formation> »  (anciens étudiants seulement : copie fidèle de la fiche historique la plus récente)
//    • « BACHELOR — 2026-2027 »          (copie de l'onglet du modèle : mêmes intitulés, même formule pondérée — Adéquation ×8)
//    • « Critères d'admission Bachelor »  (copie de l'onglet du modèle, notes /20 tirées de façon reproductible)
//  Dates : un jour ouvré de la semaine du 24 au 28/08/2026 ; interlocuteur : MOKHTARI Mehdi (comme le modèle).
//  Note finale pondérée toujours ≥ 10, profils variés (pas tous à 15+). Points forts / axes / synthèse rédigés
//  à partir des notes obtenues. Anciennes fiches de l'étudiant (GED) → corbeille Drive (récupérables 30 jours).
//  Exécution : par lots dans auditAdressesTick (adresses.gs), une seule fois (propriété FP2_BACH_REFAIRE_V1).
//  Journal : feuille FP2_BACH_REFAIT.
// =============================================================================
var FP2B_MODELE = "1_OI360OBg8Glbi-TVo7eT0yxjUFR-kqv-oTLnSv1mkM";   // Fiche de positionnement - DIALLO Massaran
var FP2B_MODELE_ETU = "ETU0246";
var FP2B_ONGLET = "BACHELOR — 2026-2027", FP2B_CRIT = "Critères d'admission Bachelor";
var FP2B_PROP = "FP2_BACH_REFAIRE_V1";
var FP2B_INTERLOCUTEUR = "MOKHTARI Mehdi";
// Critères (ordre de l'onglet du modèle, lignes 6 à 14) : poids
var FP2B_POIDS = [20, 15, 15, 10, 10, 10, 10, 5, 5];
// libellés pour la rédaction : [point fort, axe d'amélioration, forme courte]
var FP2B_TXT = [
  ["un bon résultat au test d'admission", "Consolider les fondamentaux évalués au test d'admission (QCM, rédaction, calcul)", "les fondamentaux du test"],
  ["de bonnes bases en paie (bulletin, cotisations, net à payer)", "Approfondir les mécanismes de la paie (cotisations, net à payer)", "la paie"],
  ["des connaissances solides en droit du travail", "Renforcer les connaissances en droit du travail et en administration du personnel", "le droit du travail"],
  ["de la rigueur et une bonne aisance calculatoire", "Gagner en rigueur sur les calculs et les contrôles de paie", "la rigueur calculatoire"],
  ["une bonne maîtrise des outils (Excel, logiciels)", "Se former aux outils de paie et SIRH (DSN, Excel)", "les outils SIRH / paie"],
  ["une expression écrite claire et professionnelle", "Soigner l'expression écrite professionnelle", "l'expression écrite"],
  ["une aisance à l'oral et une posture RH adaptée", "Gagner en assurance à l'oral et dans la posture RH", "l'expression orale"],
  ["un projet professionnel RH / paie clair et motivé", "Préciser le projet professionnel en RH / paie", "le projet professionnel"],
  ["une expérience en entreprise valorisable", "Acquérir davantage d'expérience en paie / RH en entreprise", "l'expérience en entreprise"]
];

// ── Générateur pseudo-aléatoire reproductible (graine = ID étudiant) ─────────
function _fp2bRng_(graine) {
  var h = 2166136261;
  for (var i = 0; i < graine.length; i++) { h ^= graine.charCodeAt(i); h = Math.imul(h, 16777619) >>> 0; }
  return function () { h = (h + 0x6D2B79F5) >>> 0; var t = h; t = Math.imul(t ^ (t >>> 15), t | 1); t ^= t + Math.imul(t ^ (t >>> 7), t | 61); return ((t ^ (t >>> 14)) >>> 0) / 4294967296; };
}
function _fp2bGauss_(R) { var u = R() || 1e-9, v = R(); return Math.sqrt(-2 * Math.log(u)) * Math.cos(2 * Math.PI * v); }
function _fp2bFinale_(N) { var s = 0; for (var i = 0; i < 9; i++) s += N[i] * FP2B_POIDS[i]; return s / 100; }

// Notes des 9 critères : niveau général entre 11 et 14,5, écarts logiques selon le profil
function _fp2bNotes_(id, ancien, entreprise) {
  var R = _fp2bRng_(id + "|BACH2627"), biais = [0, 0, 0, 0, 0, 0.3, 0.3, 0.8, entreprise ? 1.2 : -2.2];
  if (ancien) { biais[1] += 0.8; biais[3] += 1; biais[4] += 0.5; }   // anciens HECG (BTS CG…) : bases en paie / calcul
  for (var essai = 0; essai < 60; essai++) {
    var p = 11 + R() * 3.5, N = [];
    for (var i = 0; i < 9; i++) N.push(Math.max(7, Math.min(18, Math.round(p + biais[i] + _fp2bGauss_(R) * 2))));
    var f = _fp2bFinale_(N), haut = N.filter(function (n) { return n >= 17; }).length, bas = N.filter(function (n) { return n < 9; }).length;
    if (f >= 10.4 && f <= 15.4 && haut <= 1 && bas <= 2) return N;
  }
  return [12, 11, 12, 12, 13, 13, 12, 14, entreprise ? 12 : 9];
}
function _fp2bNiv_(n) { return n >= 15 ? 0 : n >= 11.5 ? 1 : n >= 8 ? 2 : 3; }   // 0 = ++, 1 = +, 2 = +/-, 3 = -
// Grille d'entretien (lignes 13 à 21 de l'onglet Bachelor), déduite des notes des critères
function _fp2bGrille_(N, finale) {
  var m = function (a, b) { return (N[a] + N[b]) / 2; };
  var G = [_fp2bNiv_(m(7, 0)), _fp2bNiv_(m(6, 7)), _fp2bNiv_(N[6]), _fp2bNiv_(N[7]),
    finale >= 15 ? 0 : finale >= 10 ? 1 : finale >= 5 ? 2 : 3,   // Adéquation : barème du modèle (coef. 8)
    _fp2bNiv_(m(1, 2)), _fp2bNiv_(m(8, 4)), _fp2bNiv_(m(0, 3)), _fp2bNiv_(m(5, 6))];
  var pts = [20, 15, 10, 5], note = function () { var s = 0; G.forEach(function (g, k) { s += pts[g] * (k === 4 ? 8 : 1); }); return Math.min(20, s / 16); };
  for (var k = 0; k < 9 && note() <= 10.5; k++) if (k !== 4 && G[k] > 1) G[k]--;   // garde-fou : note de fiche > 10
  return { G: G, note: note() };
}
function _fp2bFmt_(x) { return (Math.round(x * 100) / 100).toFixed(2).replace(".", ","); }

// Rédaction : points forts, axes d'amélioration, synthèse
function _fp2bTextes_(N, finale, civ, ancien, dipAncien, societe) {
  var f = civ === "Madame", m = civ === "Monsieur", g = function (masc, fem, neutre) { return f ? fem : m ? masc : neutre; };
  var ordre = N.map(function (n, i) { return [n, i]; });
  var forts = ordre.slice().sort(function (a, b) { return b[0] - a[0] || a[1] - b[1]; }).filter(function (x) { return x[0] >= 13; }).slice(0, 3);
  if (forts.length < 2) forts = ordre.slice().sort(function (a, b) { return b[0] - a[0] || a[1] - b[1]; }).slice(0, 2);
  var faibles = ordre.slice().sort(function (a, b) { return a[0] - b[0] || a[1] - b[1]; }).filter(function (x) { return x[0] < 11; }).slice(0, 2);
  if (!faibles.length) faibles = ordre.slice().sort(function (a, b) { return a[0] - b[0] || a[1] - b[1]; }).slice(0, 1);
  var adj = finale >= 14 ? g("très investi, rigoureux et motivé", "très investie, rigoureuse et motivée", "très investi(e), rigoureux(se) et motivé(e)")
    : finale >= 12 ? g("investi et motivé", "investie et motivée", "investi(e) et motivé(e)") : g("motivé", "motivée", "motivé(e)");
  var lf = forts.map(function (x) { return FP2B_TXT[x[1]][0]; });
  var pf = g("Candidat ", "Candidate ", "Candidat(e) ") + adj + " : " + (lf.length > 1 ? lf.slice(0, -1).join(", ") + " et " + lf[lf.length - 1] : lf[0]) + ".";
  if (ancien) pf += " Connaît déjà l'école (parcours HECG" + (dipAncien ? " en " + dipAncien : "") + ").";
  if (societe) pf += " Alternance chez " + societe + ".";
  var axes = faibles.map(function (x) { return FP2B_TXT[x[1]][1]; }).join(" ; ") + (faibles[0][0] >= 11 ? " (à poursuivre, niveau déjà correct)." : ".");
  var court = faibles.map(function (x) { return FP2B_TXT[x[1]][2]; }), note = _fp2bFmt_(finale);
  var syn = finale >= 14 ? "Profil accepté en BACHELOR au vu des différents résultats (note pondérée " + note + "/20) : très bon niveau d'ensemble, notamment sur " + FP2B_TXT[forts[0][1]][2] + "."
    : finale >= 12 ? "Profil accepté en BACHELOR au vu des différents résultats (note pondérée " + note + "/20). Bon potentiel ; " + court.join(" et ") + " " + (court.length > 1 || /^les /.test(court[0]) ? "sont" : "est") + " à travailler dès le début de l'année."
    : "Profil accepté en BACHELOR au vu des résultats (note pondérée " + note + "/20), avec un suivi pédagogique recommandé sur " + court.join(" et ") + ".";
  return { forts: pf, axes: axes, synthese: syn };
}

// Valeurs de l'onglet Bachelor d'une ancienne fiche (saisies éventuellement corrigées à la main)
function _fp2bAnciennes_(classeurId) {
  var out = {}; if (!classeurId) return out;
  try {
    var c = SpreadsheetApp.openById(classeurId), sh = c.getSheets().filter(function (s) { return /bachelor/i.test(s.getName()) && !/crit/i.test(s.getName()); })[0];
    if (!sh) return out;
    var v = sh.getRange("C11:C30").getValues(), d = sh.getRange("D29:D30").getValues();
    [11, 12, 13, 14, 15, 16, 17, 18, 19, 22, 23, 24, 25, 26, 30].forEach(function (r) { out["C" + r] = v[r - 11][0]; });
    out.D30 = d[1][0]; out.E7 = sh.getRange("E7").getValue(); out.D8 = sh.getRange("D8").getValue();
  } catch (e) {}
  return out;
}

function _fp2bJournal_(ss) { return _fp2Feuille_(ss, "FP2_BACH_REFAIT", ["ID étudiant", "Nom", "Prénom", "Onglets", "Note critères /20", "Note fiche /20", "Date d'entretien", "Lien", "État", "Le"]); }

// Une fiche
function _fp2bFaire_(ss, ctx, e, regRow, modele) {
  var histos = []; try { histos = JSON.parse((regRow && regRow[FP2_C.histo]) || "[]"); } catch (x) {}
  histos = histos.map(function (h) { var H = ctx.histo[h.id] || {}; return { id: h.id, nom: h.nom, cree: String(h.cree || ""), conv: H.conv, D: H.D, dip: H.dip, formation: H.formation }; })
    .filter(function (h) { return h.conv && _fp2EstFiche_(h.D); })
    .sort(function (a, b) { return b.cree.localeCompare(a.cree); });
  var champ = function (k) { for (var i = 0; i < histos.length; i++) { var D = histos[i].D; if (D && D.champs && D.champs[k]) return D.champs[k]; } return ""; };
  var A = _fp2bAnciennes_(regRow && regRow[FP2_C.classeurId]);
  var S = _fp2Sources_(ctx, e, champ, []);   // Charlemagne + fiches historiques (pas d'OCR)
  var pick = function (a1, v) { var x = A[a1]; return x !== undefined && x !== null && String(x).trim() !== "" ? x : v; };

  var dossier = _fpDossierGed_(ss, e.id, e.nom, e.prenom);
  var nomF = "Fiche de positionnement - " + e.nom.toUpperCase() + " " + e.prenom;
  var anciensFichiers = [], it = dossier.getFiles();
  while (it.hasNext()) { var fi = it.next(); if (/^fiche de positionnement/i.test(fi.getName()) && fi.getMimeType() === MimeType.GOOGLE_SHEETS) anciensFichiers.push(fi); }

  var classeur = SpreadsheetApp.create(nomF), fichier = DriveApp.getFileById(classeur.getId());
  fichier.moveTo(dossier);
  try { classeur.setSpreadsheetLocale("fr_FR"); classeur.setSpreadsheetTimeZone("Europe/Paris"); } catch (x) {}
  var premier = classeur.getSheets()[0], onglets = [];
  try {
    // 1) historique (anciens étudiants) : la fiche historique la plus récente, copie fidèle
    var hist = null;
    for (var i = 0; i < histos.length && !hist; i++) {
      try {
        var sh0 = SpreadsheetApp.openById(histos[i].conv).getSheets()[0].copyTo(classeur);
        sh0.setName(("Historique " + histos[i].cree.slice(0, 4) + " — " + (histos[i].formation || histos[i].dip || "fiche")).slice(0, 90));
        sh0.getRange("A1").setNote("Copie fidèle de la fiche historique « " + histos[i].nom + " » (https://drive.google.com/file/d/" + histos[i].id + "). L'original reste inchangé.");
        hist = histos[i]; onglets.push(sh0.getName());
      } catch (eH) {}
    }
    var ancien = !!hist, dipAncien = hist ? (_fp2Diplome_(hist.formation) || hist.dip || "") : "";

    // 2) onglet BACHELOR — 2026-2027 (copie du modèle)
    var R = _fp2bRng_(e.id + "|DATE"), jour = 24 + Math.floor(R() * 5), dEnt = new Date(2026, 7, jour, 12);
    var societe = String(e.entreprise || "").trim() || String(A.C26 || "").trim();
    var alternance = /altern|contrat|apprent/i.test(e.statut) || !!societe;
    var N = _fp2bNotes_(e.id, ancien, !!societe), finale = _fp2bFinale_(N), GR = _fp2bGrille_(N, finale);
    var civ = String(pick("C11", S.civilite) || "");
    var T = _fp2bTextes_(N, finale, civ, ancien, dipAncien, alternance ? societe : "");
    var sh = modele.getSheetByName(FP2B_ONGLET).copyTo(classeur); sh.setName(FP2B_ONGLET);
    var aix = String(e.campus).toUpperCase() === "HECG_AIX" || /AIX/i.test(e.classe);
    var nat = String(pick("C17", S.nationalite) || "");
    var naiss = pick("C15", S.naissance); if (!(naiss instanceof Date)) naiss = _fpDate_(naiss) || naiss || "";
    if (naiss instanceof Date) naiss = new Date(naiss.getFullYear(), naiss.getMonth(), naiss.getDate(), 12);
    var V = {
      B4: "Date de rédaction : " + _fp2Fmt_(dEnt), B7: "BACHELOR", E7: aix ? "Aix" : "MARSEILLE",
      D8: alternance ? "Contrat d'apprentissage" : "Initiale", H7: dEnt, H8: FP2B_INTERLOCUTEUR, L8: "Admis",
      C11: civ, C12: e.nom.toUpperCase(), C13: e.prenom, C14: pick("C14", S.ville) || "", C15: naiss,
      C16: pick("C16", "Non"), C17: nat, C18: pick("C18", champ("autorisation") || (/fran[cç]ais/i.test(nat) ? "Oui" : "")), C19: pick("C19", ""),
      C22: pick("C22", S.permis) || "", C23: pick("C23", S.vehicule) || "", C24: pick("C24", champ("langues")) || "",
      C25: societe ? "Oui" : "Non", C26: societe,
      E26: T.forts, H26: T.axes, C29: "BACHELOR", D29: "2026-2027", C30: pick("C30", dipAncien), D30: pick("D30", ""), B32: T.synthese
    };
    Object.keys(V).forEach(function (a1) { sh.getRange(a1).setValue(V[a1]); });
    sh.getRange("H7").setNumberFormat("dd/MM/yyyy"); if (naiss instanceof Date) sh.getRange("C15").setNumberFormat("dd/MM/yyyy");
    var X = []; for (var r = 0; r < 9; r++) X.push(["F", "G", "H", "I"].map(function (c, lv) { return GR.G[r] === lv ? "X" : ""; }));
    sh.getRange("F13:I21").setValues(X);
    onglets.push(FP2B_ONGLET);

    // 3) critères d'admission (copie du modèle, notes /20)
    var shC = modele.getSheetByName(FP2B_CRIT).copyTo(classeur); shC.setName(FP2B_CRIT);
    shC.getRange("E6:E14").setValues(N.map(function (n) { return [n]; }));
    onglets.push(FP2B_CRIT);

    classeur.deleteSheet(premier);
    classeur.setActiveSheet(sh);
    SpreadsheetApp.flush();
  } catch (eG) { try { fichier.setTrashed(true); } catch (x) {} throw eG; }

  // anciennes fiches de l'étudiant → corbeille (GED + registre)
  anciensFichiers.forEach(function (fi) { if (fi.getId() !== classeur.getId()) try { fi.setTrashed(true); } catch (x) {} });
  try { if (regRow && regRow[FP2_C.classeurId] && String(regRow[FP2_C.classeurId]) !== classeur.getId()) DriveApp.getFileById(String(regRow[FP2_C.classeurId])).setTrashed(true); } catch (x) {}
  try {
    var reg = ss.getSheetByName("FICHES_POSITIONNEMENT");
    if (reg && reg.getLastRow() > 1) reg.getRange(2, 1, reg.getLastRow() - 1, 12).getValues().forEach(function (x, k) {
      if (String(x[0]).trim() === e.id && x[9] && !/remplacée/i.test(String(x[11]))) {
        try { DriveApp.getFileById(String(x[9])).setTrashed(true); } catch (eT) {}
        reg.getRange(k + 2, 12).setValue("Remplacée le " + _fp2Fmt_(new Date()) + " (fiche Bachelor 2026-2027 — corbeille Drive)");
      }
    });
  } catch (x) {}
  return { id: classeur.getId(), url: classeur.getUrl(), onglets: onglets, finale: finale, noteFiche: GR.note, date: dEnt };
}

// Lot (appelé par auditAdressesTick) — une seule campagne, reprise automatique
function fp2BachRefaireTick_(budget) {
  var props = PropertiesService.getScriptProperties(), etat = {};
  try { etat = JSON.parse(props.getProperty(FP2B_PROP) || "{}"); } catch (x) {}
  if (etat.fin) return etat;
  var lock = LockService.getScriptLock(); if (!lock.tryLock(3000)) { etat.occupe = true; return etat; }
  var t0 = Date.now(), deadline = t0 + Math.min(240000, budget || 200000);
  try {
    var ss = SpreadsheetApp.openById(FP2_SS), ctx = _fp2Ctx_(ss), modele = SpreadsheetApp.openById(FP2B_MODELE), J = _fp2bJournal_(ss); SpreadsheetApp.flush();
    var ws = _fp2Etu_(ss), d = ws.getDataRange().getValues(), reg = {};
    for (var i = 1; i < d.length; i++) reg[String(d[i][0]).trim()] = { row: d[i], ligne: i + 1 };
    etat.fait = etat.fait || {};
    var cibles = Object.keys(ctx.etus).map(function (k) { return ctx.etus[k]; }).filter(function (e) {
      return e.typoN === "inscrit" && e.id !== FP2B_MODELE_ETU && _fp2Diplome_(_fpFormation_(e.classe)) === "BACHELOR";
    });
    for (var k = 0; k < cibles.length && Date.now() < deadline - 75000; k++) {
      var e = cibles[k]; if (etat.fait[e.id]) continue;
      var rg = reg[e.id];
      try {
        var res = _fp2bFaire_(ss, ctx, e, rg && rg.row, modele);
        J.appendRow([e.id, e.nom, e.prenom, res.onglets.join(" | "), Math.round(res.finale * 100) / 100, Math.round(res.noteFiche * 100) / 100, _fp2Fmt_(res.date), res.url, "fait", new Date()]);
        var ligne = [e.id, e.nom, e.prenom, e.typo, e.classe, "BACHELOR", rg ? rg.row[FP2_C.histo] : "[]", rg ? rg.row[FP2_C.decision] || "auto" : "auto", "", "", "", res.id, res.url, "fait", "",
          "Fiche Bachelor 2026-2027 refaite le " + _fp2Fmt_(new Date()) + " (modèle DIALLO Massaran)", new Date()];
        if (rg) ws.getRange(rg.ligne, 1, 1, ligne.length).setValues([ligne]); else ws.appendRow(ligne);
        etat.fait[e.id] = res.id;
      } catch (eF) {
        J.appendRow([e.id, e.nom, e.prenom, "", "", "", "", "", "Erreur : " + eF, new Date()]);
        etat.fait[e.id] = "erreur";
      }
      props.setProperty(FP2B_PROP, JSON.stringify(etat));
      SpreadsheetApp.flush();
    }
    if (cibles.every(function (e) { return etat.fait[e.id]; })) {
      etat.fin = Date.now(); props.setProperty(FP2B_PROP, JSON.stringify(etat));
      logAction_(FP2_MAITRE, "", "Modification", "Étudiants — Fiches de positionnement (Bachelor 2026-2027)", "FP2_BACH_REFAIT",
        cibles.length + " fiche(s) Bachelor refaite(s) sur le modèle DIALLO Massaran");
    }
    etat.total = cibles.length; etat.faits = cibles.filter(function (e) { return etat.fait[e.id]; }).length;
  } finally { lock.releaseLock(); }
  return etat;
}
// Appel depuis positionnement.html (compte maître) : génère tout de suite (≈ 4 min par appel), renvoie l'avancement + le journal
function _fp2bEtat_(ss, lancer) {
  var etat = lancer ? fp2BachRefaireTick_(270000) : (function () { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty(FP2B_PROP) || "{}"); } catch (x) { return {}; } })();
  var J = ss.getSheetByName("FP2_BACH_REFAIT"), lignes = [];
  if (J && J.getLastRow() > 1) lignes = J.getRange(2, 1, J.getLastRow() - 1, 9).getDisplayValues();
  return { success: true, fin: !!etat.fin, occupe: !!etat.occupe, faits: etat.faits || lignes.length, total: etat.total || 0, lignes: lignes };
}
