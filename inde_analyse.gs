// =============================================================================
// INDICATEURS PAR CATÉGORIE, SYNTHÈSE ET CONSEILS — complète inde.gs et inde_rapports.gs
//  _indeCats_ : mêmes chiffres que l'écran (inde-mesures.js), à garder identiques.
//  _indeAnalyse_ : points forts, axes de progression et conseils, calculés d'après les chiffres (sans IA).
// =============================================================================
var INDE_BLOC = { adm: "admission", sui: "suivi", cv: "suivi", vis: "visites", ate: "ateliers", ent: "entreprises", crea: "entreprises", lyc: "lycees" };
function _indeS_(n) { return n > 1 ? "s" : ""; }

// Une ligne : [libellé, nombre, total ou null, alerte]
function _indeCats_(T, r) {
  var B = _indeBilan_(T, r), lim = _indePlus_(T.auj, -30), R = function (v) { return !r || v === r; }, n = function (l, t) { return l.filter(t).length; }, N = B.nouveaux, NN = N.length, S = B.sans, SS = S.length, V = B.aVisiter, Y = B.lycees;
  var E = T.etus.filter(function (e) { return R(e.resp); }), P = T.ents.filter(function (e) { return R(e[6]); }), PS = P.filter(function (e) { return r || e[4]; }), co = n(PS, function (e) { return e[7] && e[7] >= lim; }), K = B.creations.filter(function (c) { return c.ok; });
  var rel = B.relancer.length, neuf = n(S, function (e) { return !e.suiviOk && !e.alerteSuivi; }), au = n(E, function (e) { return e.sit === "autre" || e.dispense; }), entV = {}, CA = [["physique", "déplacement"], ["mail", "mail"], ["tel", "téléphone"]];
  V.forEach(function (e) { var k = e.idEnt ? "id:" + e.idEnt.toUpperCase() : e.ent ? "n:" + e.ent.toLowerCase().replace(/[^a-z0-9]/g, "") : ""; if (k) entV[k] = 1; });
  var dem = function (c) { var o = {}; T.demarches.forEach(function (d) { if (d.c === c && R(d.ref)) o[d.ent] = 1; }); return Object.keys(o).length; }, pub = n(Y, function (l) { return /public/i.test(l.type); });
  return [
    { k: "general", t: "Général", l: [["Étudiants", E.length, null], ["Entreprises", P.length, null], ["Lycées", Y.length, null], ["Lycées publics", pub, Y.length], ["Lycées privés", Y.length - pub, Y.length]] },
    { k: "admission", t: "Admission des préinscrits", j: [B.admis, NN], l: [["Admis, dossier complet", B.admis, NN], ["Dossier incomplet", NN - B.admis, NN, NN - B.admis], ["Questionnaire passé et noté", B.q, NN], ["Fiche de positionnement", B.fiche, NN], ["Rendez-vous physique", B.entr, NN]] },
    { k: "suivi", t: "Suivi de l'alternance", j: [B.suivis, SS], jt: "sans alternance suivis", l: [["Avec alternance", n(E, function (e) { return e.sit === "alt" && !e.dispense; }), null], ["Sans alternance", SS, null], ["Sans contact depuis " + T.cfg.delaiSuivi + " jours ou plus", rel, SS, rel], ["Contact de moins de " + T.cfg.delaiSuivi + " jours", B.suivis, SS]]
      .concat(neuf ? [["Situation récente, à contacter", neuf, SS]] : [], au ? [["Autre situation", au, null]] : [], [["CV dans le CRM et sur la CVthèque", B.cvDus.length - B.cvManque.length, B.cvDus.length]]) },
    { k: "visites", t: "Visites en entreprise", j: [B.visites, V.length], l: [["Étudiants à visiter", V.length, null], ["Entreprises à visiter", Object.keys(entV).length, null], ["Étudiants visités", B.visites, V.length], ["Étudiants restants", V.length - B.visites, V.length, V.length - B.visites]] },
    { k: "ateliers", t: "Ateliers, étudiants sans alternance", j: [B.formes, SS], l: [["Formés aux trois ateliers", B.formes, SS], ["CV", n(S, function (e) { return e.cvAt; }), SS], ["LinkedIn", n(S, function (e) { return e.liAt; }), SS], ["Présentation du CRM", n(S, function (e) { return e.crmAt; }), SS], ["Restent à former", SS - B.formes, SS, SS - B.formes]] },
    { k: "entreprises", t: "Entreprises", j: [co, PS.length], jt: "contactées ou relancées depuis moins d'un mois", l: [["Contactées ou relancées depuis moins d'un mois", co, PS.length], ["Sans contact depuis un mois ou plus", PS.length - co, PS.length, PS.length - co], ["Contacts créés dans " + (r ? "son secteur" : "le secteur de leur auteur"), n(K, function (c) { return !c.hors; }), null], ["Contacts créés au total", K.length, null],
      ["Alternants dans une entreprise créée", n(T.placements, function (p) { return R(p.ref); }), null], ["Alternants dans " + (r ? "son secteur" : "les secteurs"), n(T.etus, function (e) { return e.sit === "alt" && (r ? e.entR === r : e.sect); }), null]].concat(CA.map(function (c) { return ["Démarchées : " + c[1], dem(c[0]), null]; })) },
    { k: "lycees", t: "Lycées", j: [B.lycContact, Y.length], jt: "contactés", l: [["Lycées contactés", B.lycContact, Y.length]].concat(CA.map(function (c) { return ["Contactés : " + c[1], n(Y, function (l) { return (l.s.notes || []).some(function (x) { return x.c === c[0]; }); }), Y.length]; }), [["Présentations obtenues", B.lycOk, Y.length]]) }];
}

// Avancement il y a une semaine (photo quotidienne), pour mesurer l'évolution : { date, v: { adm: [fait, total]… } }
function _indeAvant_(T, r) {
  var lim = _indePlus_(T.auj, -7), l = T.histo.filter(function (h) { return h.d < T.auj && h.m[r]; }), h = l.filter(function (x) { return x.d <= lim; }).pop() || l[0]; if (!h) return null;
  var m = h.m[r]; return { lib: "le " + _indeFr_(h.d), v: { adm: m.a, vis: m.v, ate: m.w, sui: m.s, ent: m.e, lyc: m.l, cv: m.c } };
}

// o : { noms (citer les étudiants, entreprises et lycées), av: { lib, v }, obj: [fait, attendu, "cette semaine"] }
function _indeAnalyse_(T, r, o) {
  o = o || {}; var B = _indeBilan_(T, r), v = _rapMes_(T, r), A = [], S = _indeS_, lim = _indePlus_(T.auj, -30), n = function (l, t) { return l.filter(t).length; };
  var noms = function (l, f, max) { if (!o.noms || !l.length) return ""; max = max || 6; return " : " + l.slice(0, max).map(f).join(", ") + (l.length > max ? " et " + (l.length - max) + " autre" + S(l.length - max) : ""); }, et = function (e) { return (e.prenom + " " + e.nom).trim(); };
  var liste = function (l) { return l.length > 1 ? l.slice(0, -1).join(", ") + " et " + l[l.length - 1] : l[0] || ""; }, nb = function (k, un, pl) { return k + " " + (k > 1 ? pl : un); };
  function axe(k, t, c, reste, C) { A.push({ k: k, t: t, n: c[0], tot: c[1], p: _rapP_(c), r: reste, c: C.filter(Boolean).join(" ") }); }
  var N0 = B.nouveaux.filter(function (e) { return !(_indeQOk_(e) && e.fiche && e.entr); });
  if (N0.length) {
    var mq = [n(N0, function (e) { return !_indeQOk_(e); }), n(N0, function (e) { return !e.fiche; }), n(N0, function (e) { return !e.entr; })], un = N0.filter(function (e) { return (_indeQOk_(e) ? 0 : 1) + (e.fiche ? 0 : 1) + (e.entr ? 0 : 1) === 1; });
    axe("adm", "Admission des préinscrits", v.adm, N0.length + " à compléter", ["Il manque " + liste([mq[0] && nb(mq[0], "questionnaire noté", "questionnaires notés"), mq[1] && nb(mq[1], "fiche de positionnement", "fiches de positionnement"), mq[2] && mq[2] + " rendez-vous physique" + S(mq[2])].filter(Boolean)) + ".",
      un.length ? (un.length > 1 ? "Commencer par les " + un.length + " dossiers auxquels il ne manque qu'une étape" : "Commencer par le dossier auquel il ne manque qu'une étape") + noms(un, et) + "." : "Regrouper le questionnaire, la fiche et l'entretien sur un même rendez-vous pour avancer plus vite."]);
  }
  var R0 = B.relancer, neuf = B.sans.filter(function (e) { return !e.suiviOk && !e.alerteSuivi; });
  if (R0.length || neuf.length) axe("sui", "Suivi des étudiants sans alternance", v.sui, (R0.length + neuf.length) + " à contacter", [
    R0.length ? nb(R0.length, "étudiant n'a", "étudiants n'ont") + " aucun échange noté par leur responsable depuis " + T.cfg.delaiSuivi + " jours" + noms(R0.slice().sort(function (a, b) { return a.ech < b.ech ? -1 : 1; }), et) + ". À appeler cette semaine, en notant l'échange dans leur carnet : sans note, le contact n'est pas compté." : "",
    neuf.length ? nb(neuf.length, "étudiant arrivé récemment attend", "étudiants arrivés récemment attendent") + " un premier échange" + noms(neuf, et) + "." : ""]);
  var V0 = B.aVisiter.filter(function (e) { return !e.visOk; });
  if (V0.length) {
    var fa = +T.auj.slice(5, 7) >= 8 ? +T.auj.slice(0, 4) + 1 : +T.auj.slice(0, 4), fin = fa + "-06-30", sem = Math.max(1, Math.ceil((new Date(fin + "T12:00:00Z") - new Date(T.auj + "T12:00:00Z")) / 6048e5)), par = Math.ceil(V0.length / sem), pl = n(V0, function (e) { return e.visPlan; }), ca = n(V0, function (e) { return e.visC; }), pa = n(V0, function (e) { return e.rdvAtt && e.rdvAtt[1] < T.auj; }), g = {};
    V0.forEach(function (e) { if (e.ent) (g[e.ent] = g[e.ent] || []).push(e); }); g = Object.keys(g).filter(function (k) { return g[k].length > 1; }).map(function (k) { return [k, g[k].length]; }).sort(function (a, b) { return b[1] - a[1]; });
    axe("vis", "Visites en entreprise", v.vis, V0.length + " à visiter", [T.auj.slice(5) > "06-30" && T.auj.slice(5) < "08-01" ? "Terminer les visites restantes." : "Pour voir tous les alternants avant le 30 juin, prévoir " + par + " visite" + S(par) + " par semaine" + (pl ? " (" + pl + " déjà planifiée" + S(pl) + ")" : "") + ".",
      pa ? nb(pa, "rendez-vous passé attend d'être confirmé", "rendez-vous passés attendent d'être confirmés") + " « Honoré » dans le Suivi des RDV." : "", ca ? nb(ca, "visite est notée", "visites sont notées") + " dans le carnet mais absente" + S(ca) + " du Suivi des RDV : l'y saisir suffit pour qu'elle" + S(ca) + " compte" + (ca > 1 ? "nt" : "") + "." : "",
      g.length ? "Grouper les visites des entreprises qui accueillent plusieurs alternants" + noms(g, function (x) { return x[0] + " (" + x[1] + ")"; }, 4) + "." : ""]);
  }
  var F0 = B.sans.filter(function (e) { return !(e.cvAt && e.liAt && e.crmAt); });
  if (F0.length) {
    var at = [["atelier CV", n(F0, function (e) { return !e.cvAt; })], ["atelier LinkedIn", n(F0, function (e) { return !e.liAt; })], ["présentation du CRM", n(F0, function (e) { return !e.crmAt; })]].filter(function (x) { return x[1]; }).sort(function (a, b) { return b[1] - a[1]; }), pr = F0.filter(function (e) { return (e.cvAt ? 1 : 0) + (e.liAt ? 1 : 0) + (e.crmAt ? 1 : 0) === 2; });
    axe("ate", "Ateliers des étudiants sans alternance", v.ate, F0.length + " à former", ["Restent à faire : " + liste(at.map(function (x) { return x[0] + " pour " + x[1]; })) + ".", at[0][1] > 2 ? "Une séance collective « " + at[0][0] + " » fait avancer le plus grand nombre d'étudiants." : "",
      pr.length ? (pr.length > 1 ? pr.length + " étudiants n'ont plus qu'un atelier à suivre" : "Un étudiant n'a plus qu'un atelier à suivre") + noms(pr, et) + "." : ""]);
  }
  var C0 = B.cvManque;
  if (C0.length) { var a1 = n(C0, function (e) { return !e.cvCrm; }), a2 = n(C0, function (e) { return !e.cvSite; }); axe("cv", "CV des étudiants", v.cv, C0.length + " à récupérer", [liste([a1 && a1 + " à déposer dans le CRM", a2 && a2 + " à publier sur la CVthèque"].filter(Boolean)) + noms(C0, et) + ".", "Demander le CV à la fin de l'atelier CV, puis le déposer aussitôt."]); }
  var P0 = T.ents.filter(function (e) { return e[4] && (!r || e[6] === r) && !(e[7] && e[7] >= lim); });
  if (P0.length) { var ja = P0.filter(function (e) { return !e[7]; }), q = Math.ceil(P0.length / 4); axe("ent", "Entreprises contactées ou relancées", v.ent, P0.length + " à relancer", ["À raison de " + q + " entreprise" + S(q) + " par semaine, toutes seront contactées en un mois.",
    ja.length ? "Commencer par " + (ja.length > 1 ? "les " + ja.length + " qui n'ont jamais été contactées" : "celle qui n'a jamais été contactée") + noms(ja, function (e) { return e[1]; }, 5) + "." : "Commencer par les échanges les plus anciens" + noms(P0.slice().sort(function (a, b) { return a[7] < b[7] ? -1 : 1; }), function (e) { return e[1]; }, 5) + ".", "Noter chaque appel, mail ou passage dans le carnet de l'entreprise."]); }
  if (o.obj && o.obj[1] && o.obj[0] < o.obj[1]) axe("crea", "Nouveaux contacts d'entreprises", o.obj.slice(0, 2), (o.obj[1] - o.obj[0]) + " de plus attendu" + S(o.obj[1] - o.obj[0]), [nb(o.obj[0], "contact ajouté", "contacts ajoutés") + " " + o.obj[2] + " pour " + o.obj[1] + " attendu" + S(o.obj[1]) + ".", "La carte du dossier étudiant montre en jaune les entreprises du secteur à prospecter : les ajouter avec leur SIRET et un contact."]);
  var Y0 = B.lycees.filter(function (l) { return !l.s.etat || l.s.etat === "À contacter"; }), ra = B.lycees.filter(function (l) { return _indeJour_(l.s.alerte) && _indeJour_(l.s.alerte) <= T.auj; }), sp = n(B.lycees, function (l) { return l.s.etat === "Contacté" || l.s.etat === "À relancer"; });
  if (Y0.length) { var ry = r ? 5 : 5 * Math.max(1, Object.keys(B.lycees.reduce(function (z, l) { if (l.resp) z[l.resp] = 1; return z; }, {})).length), sm = Math.ceil(Y0.length / ry); axe("lyc", "Lycées contactés", v.lyc, Y0.length + " à contacter", [Y0.length > 5 ? "À raison de " + ry + " lycées par semaine" + (r ? "" : " pour toute l'équipe") + ", tous seront contactés en " + sm + " semaine" + S(sm) + "." : "Terminer par " + (Y0.length > 1 ? "les " + Y0.length + " lycées restants" : "le lycée restant") + noms(Y0, function (l) { return l.nom; }) + ".",
    ra.length ? nb(ra.length, "rappel est arrivé", "rappels sont arrivés") + " à échéance" + noms(ra, function (l) { return l.nom; }, 4) + "." : "", sp ? "Relancer aussi " + (sp > 1 ? "les " + sp + " lycées déjà contactés" : "le lycée déjà contacté") + " pour obtenir une présentation." : ""]); }
  A.sort(function (a, b) { var f = function (x) { return x.p - (x.k === "sui" && R0.length ? 15 : 0); }; return f(a) - f(b); });
  // Points forts, évolution et résumé
  var I = RAP_IND.map(function (i) { var p = _rapP_(v[i[0]]), q0 = o.av ? _rapP_(o.av.v[i[0]]) : null; return { k: i[0], t: i[1], p: p, n: v[i[0]][0], tot: v[i[0]][1], evo: p === null || q0 === null ? null : p - q0 }; }).filter(function (i) { return i.p !== null; });
  var pt = function (x) { return Math.abs(x) + " point" + S(Math.abs(x)); }, haut = I.filter(function (i) { return i.p >= 80; }), bas = I.filter(function (i) { return i.p < 50; }), up = I.filter(function (i) { return i.evo > 0; }).sort(function (a, b) { return b.evo - a.evo; }), dn = I.filter(function (i) { return i.evo < 0; }).sort(function (a, b) { return a.evo - b.evo; });
  var forts = haut.map(function (i) { return i.t + " : " + i.p + " % (" + i.n + " sur " + i.tot + ")"; }).concat(up.filter(function (i) { return i.p < 80; }).slice(0, 3).map(function (i) { return i.t + " : + " + pt(i.evo) + " depuis " + o.av.lib + " (" + i.p + " %)"; }));
  var min = function (x) { return x.charAt(0).toLowerCase() + x.slice(1); }, tx = [];
  if (!I.length) tx.push("Aucun indicateur à suivre pour le moment.");
  else {
    tx.push("Sur " + I.length + " indicateur" + S(I.length) + " : " + liste([haut.length && haut.length + " à 80 % ou plus", I.length - haut.length - bas.length && (I.length - haut.length - bas.length) + " entre 50 et 79 %", bas.length && bas.length + " sous 50 %"].filter(Boolean)) + ".");
    if (o.av) tx.push(up.length || dn.length ? "Depuis " + o.av.lib + ", " + liste([up[0] && "la plus forte progression concerne « " + min(up[0].t) + " » (+ " + pt(up[0].evo) + ")", dn[0] && "le recul le plus net « " + min(dn[0].t) + " » (– " + pt(dn[0].evo) + ")"].filter(Boolean)) + "." : "Les chiffres sont stables depuis " + o.av.lib + ".");
    tx.push(A.length ? "Priorité" + S(Math.min(2, A.length)) + " : " + liste(A.slice(0, 2).map(function (a) { return min(a.t) + " (" + a.r + ")"; })) + "." : "Tous les objectifs sont atteints.");
  }
  return { texte: tx.join(" "), forts: forts, axes: A };
}

// Corps commun des mails : synthèse, axes et conseils, puis tous les indicateurs par catégorie
function _indeCorpsMail_(T, r, an, o) {
  o = o || {}; var b = o.blocs || {}, vu = function (k) { return b[k] !== false; }, coul = function (p) { return p === null ? "#64748b" : p >= 80 ? "#15803d" : p >= 50 ? "#b45309" : "#b91c1c"; }, H = _indeH_, h = "", td = 'style="padding:6px 0;border-bottom:1px solid #e2e8f0', h3 = function (t) { return '<h3 style="font-size:16px;color:#1A4E8A;margin:26px 0 8px">' + t + "</h3>"; };
  if (vu("conseils")) {
    var A = an.axes.filter(function (a) { return vu(INDE_BLOC[a.k]); }).slice(0, o.max || 4);
    h += h3("Synthèse") + '<p style="margin:0;padding:12px 14px;background:#f1f5f9;border-radius:8px">' + H(an.texte) + "</p>";
    if (an.forts.length) h += h3("Points forts") + '<ul style="margin:0;padding-left:20px">' + an.forts.map(function (f) { return '<li style="margin:3px 0">' + H(f) + "</li>"; }).join("") + "</ul>";
    if (A.length) h += h3("Axes de progression et conseils") + '<table role="presentation" style="width:100%;border-collapse:collapse;font-size:14px">' + A.map(function (a) { return '<tr><td style="padding:10px 14px 10px 0;border-bottom:1px solid #e2e8f0;vertical-align:top;width:58px;font-size:18px;font-weight:bold;color:' + coul(a.p) + '">' + a.p + ' %</td><td style="padding:10px 0;border-bottom:1px solid #e2e8f0"><b>' + H(a.t) + "</b>, " + H(a.r) + '<br><span style="color:#475569">' + H(a.c) + "</span></td></tr>"; }).join("") + "</table>";
  }
  h += o.milieu || "";
  h += h3("Tous les indicateurs");
  _indeCats_(T, r).forEach(function (g) {
    if (g.k !== "general" && !vu(g.k)) return; var p = g.j ? _rapP_(g.j) : null, l = g.l; if (g.j && !g.j[1] && !l.some(function (x) { return x[1]; })) return;
    if (g.k === "entreprises" && o.obj && o.obj[1]) l = l.concat([["Contacts ajoutés " + o.obj[2] + ", sur l'objectif", o.obj[0], o.obj[1]]]);
    h += '<table style="width:100%;border-collapse:collapse;font-size:14px;margin:0 0 18px"><tr><th colspan="2" style="text-align:left;padding:6px 0;border-bottom:2px solid #1A4E8A">' + H(g.t) + '</th><th style="text-align:right;padding:6px 0;border-bottom:2px solid #1A4E8A;color:' + coul(p) + '">' + (p === null ? "" : p + " %") + "</th></tr>" + l.map(function (x) {
      return "<tr><td " + td + '">' + H(x[0]) + "</td><td " + td + ';text-align:right;white-space:nowrap;padding-left:10px">' + (x[3] ? '<b style="color:#b91c1c">' + x[1] + "</b>" : "<b>" + x[1] + "</b>") + (x[2] ? " sur " + x[2] : "") + "</td><td " + td + ';text-align:right;width:58px;color:#64748b">' + (x[2] ? _rapP_([x[1], x[2]]) + " %" : "") + "</td></tr>";
    }).join("") + "</table>";
  });
  return h;
}
