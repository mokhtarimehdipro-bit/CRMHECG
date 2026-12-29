// ==========================================
// LIEN « SALLES & SIMULATIONS » → « PERSONNEL ENCADRANT » (demande direction 29/12/2026)
// ==========================================
// Les formateurs affectés aux épreuves des simulations (epreuve.formateurs = [{id:"F-<ID Adultes>"}]) reçoivent
// automatiquement la classe et la matière de l'épreuve dans leur fiche (feuille Adultes : I = Matières, O = Classes).
// Colonne « Imputé simulations (JSON) » : { c:[classes ajoutées], m:[matières ajoutées], d:[{c, m, s:[sessions]}] }.
//  - ce qui a été saisi à la main n'est jamais retiré ni dupliqué ;
//  - ce qui a été ajouté par une simulation est retiré quand plus aucune épreuve ne le justifie.
var PSIM_COL = "Imputé simulations (JSON)";

function _psimCle_(s) { return String(s || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").toUpperCase().replace(/[^A-Z0-9]+/g, " ").trim(); }
function _psimListe_(v) { return String(v || "").split(",").map(function (x) { return x.trim(); }).filter(Boolean); }
function _psimColonne_(entete) { for (var c = 15; c < entete.length; c++) if (String(entete[c]).trim() === PSIM_COL) return c; return -1; }
function _psimLire_(v) { var o = null; try { o = JSON.parse(String(v || "null")); } catch (e) {} o = o || {}; return { c: o.c || [], m: o.m || [], d: o.d || [] }; }

// Affectations de toutes les simulations : id formateur → [{ c: classe, m: matière, s: [titres des sessions] }]
function _psimAffectations_(ss) {
  var d = _exsimSheet_(ss).getDataRange().getValues(), out = {};
  for (var i = 1; i < d.length; i++) {
    if (!d[i][0]) continue;
    var S = _exsimLireLigne_(d[i]), titre = String(d[i][1] || "").trim();
    // Simulation illisible : on arrête tout plutôt que de retirer des affectations à tort
    if (!S || !S.titre) throw new Error("Simulation illisible : " + d[i][0]);
    (S.epreuves || []).forEach(function (e) {
      var cl = String(e.classe || "").trim(), mt = String(e.matiere || "").replace(/\s*,\s*/g, " - ").trim();   // la virgule sépare les matières dans la fiche
      if (!cl && !mt) return;
      (e.formateurs || []).forEach(function (f) {
        var id = String(f.id || "").replace(/^F-/, ""); if (!id) return;
        var L = out[id] = out[id] || [], x = null;
        L.forEach(function (y) { if (_psimCle_(y.c) === _psimCle_(cl) && _psimCle_(y.m) === _psimCle_(mt)) x = y; });
        if (!x) L.push(x = { c: cl, m: mt, s: [] });
        if (titre && x.s.indexOf(titre) === -1) x.s.push(titre);
      });
    });
  }
  return out;
}

// Fusionne : (liste de la fiche − anciens ajouts automatiques) + valeurs des simulations absentes de la saisie manuelle
function _psimFusion_(actuel, anciens, voulus) {
  var old = {}, vu = {}, auto = [];
  anciens.forEach(function (x) { old[_psimCle_(x)] = 1; });
  var base = actuel.filter(function (x) { return !old[_psimCle_(x)]; });
  base.forEach(function (x) { vu[_psimCle_(x)] = 1; });
  voulus.forEach(function (x) { var k = _psimCle_(x); if (k && !vu[k]) { vu[k] = 1; auto.push(x); } });
  return { liste: base.concat(auto), auto: auto };
}

// Met les fiches à jour. À appeler sous verrou. Renvoie le nombre de fiches modifiées.
function _psimSynchroniser_(ss, auteur, role) {
  var A = _psimAffectations_(ss), ws = _getFormateursSheet_(ss), d = ws.getDataRange().getValues();
  var col = _psimColonne_(d[0]);
  if (col < 0) {
    col = Math.max(15, d[0].length);
    if (ws.getMaxColumns() < col + 1) ws.insertColumnsAfter(ws.getMaxColumns(), col + 1 - ws.getMaxColumns());
    ws.getRange(1, col + 1).setValue(PSIM_COL);
  }
  var det = [];
  for (var i = 1; i < d.length; i++) {
    if (!d[i][0]) continue;
    var L = A[String(d[i][0])] || [], brut = String(d[i][col] || "");
    if (!L.length && !brut) continue;
    var av = _psimLire_(brut), mats = _psimListe_(d[i][8]), cls = _psimListe_(d[i][14]);
    var M = _psimFusion_(mats, av.m, L.map(function (x) { return x.m; })), C = _psimFusion_(cls, av.c, L.map(function (x) { return x.c; }));
    var json = L.length ? JSON.stringify({ c: C.auto, m: M.auto, d: L }) : "";
    var chM = M.liste.join("|") !== mats.join("|"), chC = C.liste.join("|") !== cls.join("|");
    if (chM) ws.getRange(i + 1, 9).setNumberFormat("@").setValue(M.liste.join(", "));
    if (chC) ws.getRange(i + 1, 15).setNumberFormat("@").setValue(C.liste.join(","));
    if (json !== brut) ws.getRange(i + 1, col + 1).setNumberFormat("@").setValue(json);
    if (chM || chC) det.push((d[i][2] + " " + d[i][1]).trim() + " : classes [" + cls.join(", ") + "] → [" + C.liste.join(", ") + "] ; matières [" + mats.join(", ") + "] → [" + M.liste.join(", ") + "]");
  }
  _invalidatePersonnelExtCache_(); bumpDataVersion_();   // les listes déjà en cache sont relues
  if (det.length) logAction_(auteur || "Système", role || "Auto", "Modification", "Vie scolaire — Personnel encadrant (simulations)", "Adultes",
    det.length + " fiche(s) mise(s) à jour depuis Salles & Simulations — " + det.join(" / ").slice(0, 4000));
  return det.length;
}

// Signature des affectations d'une simulation : évite de tout relire si rien n'a changé
function _psimSignature_(S) {
  return JSON.stringify([(S && S.titre) || "", ((S && S.epreuves) || []).map(function (e) {
    return [e.classe, e.matiere, (e.formateurs || []).map(function (f) { return f.id; }).sort()].join("|");
  }).sort()]);
}
// Après enregistrement / suppression d'une simulation : ne bloque jamais l'opération principale
function _psimApres_(ss, avant, apres, auteur, role) {
  try { if (_psimSignature_(avant) !== _psimSignature_(apres)) return { fiches: _psimSynchroniser_(ss, auteur, role) }; }
  catch (e) { console.error("_psimApres_ : " + e); return { erreur: String(e) }; }
  return { fiches: 0 };
}
