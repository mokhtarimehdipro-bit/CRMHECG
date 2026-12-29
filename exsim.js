/* Simulations d'examens blancs — Vie scolaire › Salles & Simulations › Simulations (refonte nov. 2026)
   Backend : exsim.gs (action 'exsim', op ref|liste|get|enregistrer|supprimer).
   Dépend de vie_scolaire.html : api(), _apiFresh(), toast(), refMatieres.
   Règles dures : une salle = une seule classe à la fois ; un surveillant = une seule salle à la fois ;
   un surveillant n'est proposé que sur ses disponibilités (par défaut : toute la semaine).
   L'optimisation (regroupement + mélange nominatif + plans de classe) n'est ouverte qu'une fois la semaine « terminée ». */
(function () {
const $ = id => document.getElementById(id);
const esc = s => String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
const JOURS = ['Lundi', 'Mardi', 'Mercredi', 'Jeudi', 'Vendredi', 'Samedi'];
const COUL = ['#2563eb', '#ea580c', '#059669', '#9333ea', '#dc2626', '#0891b2', '#a16207', '#db2777', '#4f46e5', '#4d7c0f', '#0f766e', '#b45309'];
const h2m = h => { const m = String(h || '').match(/^(\d{1,2}):(\d{2})$/); return m ? (+m[1]) * 60 + (+m[2]) : NaN; };
const m2h = m => String(Math.floor(m / 60)).padStart(2, '0') + ':' + String(m % 60).padStart(2, '0');
const ov = (a0, a1, b0, b1) => a0 < b1 && b0 < a1;
const uid = p => (p || 'E') + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
// « Prénom NOM » → « NOM Prénom » (les mots tout en majuscules forment le nom)
const nomTri = n => { const w = String(n || '').trim().split(/\s+/), up = w.filter(x => /[A-ZÀ-Þ]/.test(x) && x === x.toUpperCase()), lo = w.filter(x => !up.includes(x)); return (up.length ? up.join(' ') + ' ' + lo.join(' ') : w.join(' ')).trim(); };
const norm = s => String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase();
const PPM = 1.35; // pixels par minute dans l'EDT

const X = { ref: null, id: null, version: '', S: null, ecriture: false, dirty: false, onglet: 'params', classeSel: null, draft: null,
  dispoEdit: null, jourVue: 'tous', gVue: 'chrono', etatVue: 'salle', etatFiltre: '', etatVersion: 'optim', prop: null, planSel: null, derniereDuree: 120 };

/* ---------- appels serveur ---------- */
const lire = extra => _apiFresh('exsim', extra, null);
async function chargerRef(force) {
  if (X.ref && !force) return X.ref;
  const r = await lire({ op: 'ref' });
  if (!r.success) throw new Error(r.message || 'Référentiel indisponible');
  X.ref = r; return r;
}

/* ---------- accès aux données ---------- */
const S = () => X.S;
const salle = id => (S().salles || []).find(s => s.id === id) || { id, num: String(id).split('||')[1] || id, campus: String(id).split('||')[0] || '', capacite: 0 };
const surv = id => (S().surveillants || []).find(s => s.id === id);
const plan = id => (X.ref && X.ref.plans && X.ref.plans[id]) || null;
// Disposition des bureaux d'une salle : rangées de l'avant vers le fond, chaque rangée = tailles des bureaux de gauche à droite
// (défaut : 2 bureaux de 2 par rangée ; « plan » = plan de salle enregistré)
const DISPO_MOTIFS = { '2x2': [2, 2], '2x3': [3, 3] };
function rangsPreset(motif, cap) {
  const R = [], t = motif.reduce((a, b) => a + b, 0); let rest = Math.max(0, cap || 0);
  while (rest > 0) { if (rest >= t) { R.push(motif.slice()); rest -= t; } else { const r = []; motif.forEach(b => { const k = Math.min(b, rest); if (k > 0) r.push(k); rest -= k; }); R.push(r); } }
  return R;
}
function rangsSalle(id) {   // null = plan de salle enregistré
  const sa = ((S() && S().salles) || []).find(x => x.id === id), d = sa && sa.dispo;
  if (d && d.mode === 'plan' && plan(id)) return null;
  if (d && Array.isArray(d.rangs) && d.rangs.length) return d.rangs;
  if (plan(id)) return null;
  return rangsPreset(DISPO_MOTIFS['2x2'], salle(id).capacite || 0);
}
// Bureau du professeur / surveillant : a = avant, f = fond ; g / c / d = gauche, centre, droite (défaut avant centre)
const PROF_POS = { ag: 'Avant gauche', ac: 'Avant centre', ad: 'Avant droite', fg: 'Fond gauche', fc: 'Fond centre', fd: 'Fond droite' };
function profPos(id) { const sa = ((S() && S().salles) || []).find(x => x.id === id); return sa && PROF_POS[sa.prof] ? sa.prof : 'ac'; }
function typeDispo(id) {
  const R = rangsSalle(id), sa = (S().salles || []).find(x => x.id === id), d = sa && sa.dispo;
  if (!R) return 'plan';
  if (d && d.type) return d.type;
  return '2x2';
}
function capSalle(id) {
  const R = rangsSalle(id); if (R) { const n = R.reduce((t, r) => t + r.reduce((a, b) => a + b, 0), 0); if (n || !plan(id)) return n || salle(id).capacite || 0; }
  const p = plan(id);
  if (p) { const n = p.bureaux.filter(b => b.type !== 'prof').reduce((t, b) => t + (b.places || []).length, 0); if (n) return n; }
  return salle(id).capacite || 0;
}
// Tiers temps : S().tt = { cléÉtudiant: true } ; +1/3 de la durée — APRÈS l'épreuve le matin, AVANT l'épreuve l'après-midi
const cleTT = p => p.id || ((p.classe || '') + '|' + (p.nom || ''));
const estTT = p => !!(p && S().tt && S().tt[cleTT(p)]);
function heuresTT(a0, a1) { const x = Math.round((a1 - a0) / 3); return a0 < 12 * 60 ? [a0, a1 + x] : [a0 - x, a1]; }
const horaires = (p, a0, a1) => { if (!estTT(p)) return m2h(a0) + '–' + m2h(a1); const h = heuresTT(a0, a1); return 'TT ' + m2h(h[0]) + '–' + m2h(h[1]); };
// Absents certains : S().absents = { cléÉtudiant: true } — retirés des plans, de l'optimisation et des émargements
const estAbsent = p => !!(p && S().absents && S().absents[cleTT(p)]);
const presents = c => etudiants(c).filter(e => !estAbsent(Object.assign({ classe: c }, e)));
const effPresent = c => Math.max(0, effectif(c) - (etudiants(c).length - presents(c).length));
const estOral = e => !!e && e.nature === 'oral';   // nature de l'épreuve : écrit (défaut) ou oral — seuls les écrits vont dans les plans de salle
const etudiants = c => (X.ref && X.ref.etudiants && X.ref.etudiants[c]) || [];
function effectif(c) { const n = etudiants(c).length; if (n) return n; const k = (S().classes || []).find(x => x.classe === c); return k ? k.effectif || 0 : 0; }
const couleur = c => { const i = (S().classes || []).findIndex(x => x.classe === c); return COUL[(i < 0 ? 0 : i) % COUL.length]; };
const dateJour = j => { if (!S().lundi) return ''; const d = new Date(S().lundi + 'T12:00:00'); d.setDate(d.getDate() + j); return String(d.getDate()).padStart(2, '0') + '/' + String(d.getMonth() + 1).padStart(2, '0'); };
const libJour = j => JOURS[j] + (S().lundi ? ' ' + dateJour(j) : '');
const h0 = () => h2m(S().hDebut || '08:00'), h1 = () => h2m(S().hFin || '19:00');
const lecture = () => !X.ecriture || S().statut === 'terminee';
// Mission annexe (rôle « ne peut pas surveiller en même temps ») qui retient la personne sur ce créneau
function missionDe(s, jour, a0, a1) { const q = s && (S().roles || []).find(x => x.id === s.id && x.jour === +jour && (z => ov(z[0], z[1], a0, a1))(zoneDemi(x.demi)) && defRole(x.role).occ); return q ? q.role : ''; }
function dispoOk(s, jour, a0, a1) {
  if (missionDe(s, jour, a0, a1)) return false;   // retenu par une mission annexe
  const pl = s.dispo && s.dispo[String(jour)];
  if (!pl) return true;                       // pas de restriction = disponible toute la journée
  return pl.some(p => h2m(p[0]) <= a0 && h2m(p[1]) >= a1);
}
const missionsTxt = (s, jour) => [0, 1].map(d => { const q = (S().roles || []).find(x => x.id === s.id && x.jour === +jour && x.demi === d && defRole(x.role).occ); return q ? q.role + (d ? ' après-midi' : ' matin') : ''; }).filter(Boolean).join(', ');
function dispoTexte(s, jour) { const m = missionsTxt(s, jour); return dispoBase(s, jour) + (m ? ' · ' + m : ''); }
function dispoBase(s, jour) {
  const pl = s.dispo && s.dispo[String(jour)];
  if (!pl) return 'Toute la journée';
  if (!pl.length) return 'Absent';
  const ab = s.abs && s.abs[String(jour)];
  if (ab && ab.length) return 'Absent ' + ab.map(p => p[0] + '–' + p[1]).join(', ');
  return 'Présent ' + pl.map(p => p[0] + '–' + p[1]).join(', ');
}
function partage(ep) { // répartition de l'effectif entre les salles de l'épreuve (sa.n = effectif fixé à la main : demi-groupe…)
  let rest = effectif(ep.classe); const out = {};
  ep.salles.forEach(sa => { if (sa.n != null && sa.n !== '') { out[sa.id] = Math.max(0, +sa.n || 0); rest -= out[sa.id]; } });
  rest = Math.max(0, rest);
  const ss = ep.salles.filter(sa => !(sa.n != null && sa.n !== '')).sort((a, b) => capSalle(b.id) - capSalle(a.id));
  ss.forEach((sa, i) => { const n = i === ss.length - 1 ? rest : Math.min(rest, capSalle(sa.id)); out[sa.id] = n; rest -= n; });
  return out;
}
// Matières propres aux simulations (absentes du référentiel des notes)
const MATIERES_SIM = {
  GPME: ['CEJM', 'Anglais', 'CGE', 'GRH', 'GDR', 'SFDT', 'GRCF'],
  BACHELOR: ['Bloc 1', 'Bloc 2', 'Bloc 3', 'Bloc 4']
};
function matieresDe(c) {
  const out = new Set((X.ref.matieresExb || {})[c] || []);
  const ref = (typeof refMatieres !== 'undefined' && refMatieres) || window.refMatieres || {}, nc = norm(c);
  const gpme = nc.includes('GPME'), bach = nc.includes('BACH');
  if (gpme) MATIERES_SIM.GPME.forEach(m => out.add(m));
  if (bach) MATIERES_SIM.BACHELOR.forEach(m => out.add(m));
  Object.keys(ref).forEach(k => {
    const ok = (k === 'BTS CG' && nc.includes('BTS') && !gpme) || (k === 'DSCG' && nc.includes('DSCG')) || (k === 'DCG' && nc.includes('DCG') && !nc.includes('DSCG')) || nc.includes(norm(k));
    if (ok) ref[k].forEach(m => out.add(m.matiere));
  });
  return [...out];
}

/* ---------- relais de surveillance ----------
   sa.cren = { idSurv: ["16:30","17:30"] } : ce surveillant ne couvre qu'une partie de l'épreuve (relais).
   Sans entrée dans cren → il couvre toute l'épreuve. Une salle est « couverte » quand l'union des créneaux = toute l'épreuve. */
function fen(sa, sid, e) {
  const a0 = h2m(e.debut), a1 = h2m(e.fin), c = sa.cren && sa.cren[sid];
  return c ? [Math.max(a0, h2m(c[0])), Math.min(a1, h2m(c[1]))] : [a0, a1];
}
const fenR = (r, sid) => { const c = r.cren && r.cren[sid]; if (c && r.groupe) return [h2m(c[0]), h2m(c[1])];   // groupe d'optimisation : le relais peut couvrir un tiers temps
  return c ? [Math.max(r.a0, h2m(c[0])), Math.min(r.a1, h2m(c[1]))] : [r.a0, r.a1]; };
function trous(sa, e) { // créneaux de l'épreuve où personne ne surveille la salle
  const a0 = h2m(e.debut), a1 = h2m(e.fin), out = []; let t = a0;
  sa.surv.map(sid => fen(sa, sid, e)).filter(w => w[1] > w[0]).sort((x, y) => x[0] - y[0])
    .forEach(w => { if (w[0] > t) out.push([t, Math.min(w[0], a1)]); t = Math.max(t, w[1]); });
  if (t < a1) out.push([t, a1]);
  return out.filter(z => z[1] > z[0]);
}
const libZ = L => L.map(z => m2h(z[0]) + '–' + m2h(z[1])).join(', ');
function interZ(A, B) { const out = []; A.forEach(a => B.forEach(b => { const x = Math.max(a[0], b[0]), y = Math.min(a[1], b[1]); if (y > x) out.push([x, y]); })); return out.sort((p, q) => p[0] - q[0]); }
function moinsZ(A, o) { const out = []; A.forEach(a => { if (!ov(a[0], a[1], o[0], o[1])) { out.push(a); return; } if (o[0] > a[0]) out.push([a[0], o[0]]); if (o[1] < a[1]) out.push([o[1], a[1]]); }); return out; }
// Créneaux de l'épreuve D pendant lesquels ce surveillant est libre (dispos − autres surveillances)
function libres(sid, D, salleId) {
  const s = surv(sid); if (!s) return [];
  let L = [[h2m(D.debut), h2m(D.fin)]];
  const pl = s.dispo && s.dispo[String(D.jour)];
  if (pl) L = interZ(L, pl.map(p => [h2m(p[0]), h2m(p[1])]));
  (S().roles || []).forEach(x => { if (x.id === sid && x.jour === D.jour && defRole(x.role).occ) L = moinsZ(L, zoneDemi(x.demi)); });
  D.salles.forEach(sa => { if (sa.id !== salleId && sa.surv.includes(sid)) L = moinsZ(L, fen(sa, sid, D)); });
  S().epreuves.forEach(e => { if (e.id !== D.id && e.jour === D.jour) e.salles.forEach(sa => { if (sa.id !== salleId && sa.surv.includes(sid)) L = moinsZ(L, fen(sa, sid, e)); }); });
  return L.filter(z => z[1] - z[0] >= 5);
}
// Mini-analyse : pour chaque trou de surveillance de la salle, qui peut le couvrir (seul, ou par relais successifs)
function suggestions(D, sa) {
  const T = trous(sa, D); if (!T.length) return [];
  const cands = S().surveillants.filter(v => !sa.surv.includes(v.id)).map(v => ({ id: v.id, L: libres(v.id, D, sa.id) })).filter(c => c.L.length);
  return T.map(z => {
    const entiers = cands.filter(c => c.L.some(w => w[0] <= z[0] && w[1] >= z[1])).map(c => [{ sid: c.id, a0: z[0], a1: z[1] }]);
    if (entiers.length) return { trou: z, plans: entiers.slice(0, 4), manque: [] };
    const plan = [], manque = []; let t = z[0];
    while (t < z[1]) {
      let best = null;
      cands.forEach(c => { if (plan.some(p => p.sid === c.id)) return; c.L.forEach(w => { if (w[0] <= t && w[1] > t && (!best || w[1] > best.fin)) best = { sid: c.id, fin: Math.min(w[1], z[1]) }; }); });
      if (best) { plan.push({ sid: best.sid, a0: t, a1: best.fin }); t = best.fin; continue; }
      let prochain = z[1];   // personne à partir de t : on saute jusqu'au prochain surveillant libre
      cands.forEach(c => { if (!plan.some(p => p.sid === c.id)) c.L.forEach(w => { if (w[0] > t && w[0] < prochain) prochain = w[0]; }); });
      manque.push([t, prochain]); t = prochain;
    }
    return { trou: z, plans: plan.length ? [plan] : [], manque };
  });
}

/* ---------- contrôles ---------- */
// Une salle peut accueillir plusieurs classes / demi-groupes en même temps (alerte si l'effectif total dépasse la capacité),
// y compris deux épreuves de la même classe (demi-groupes) : jamais bloquant, seulement signalé.
function etatSalle(id, D) {
  const a0 = h2m(D.debut), a1 = h2m(D.fin), autres = [];
  for (const e of S().epreuves) {
    if (e.id === D.id || e.jour !== D.jour || !ov(a0, a1, h2m(e.debut), h2m(e.fin))) continue;
    if (!e.salles.some(sa => sa.id === id)) continue;
    autres.push(e);
  }
  if (!autres.length) return { ok: true };
  const ici = D.salles.some(sa => sa.id === id) ? (partage(D)[id] || 0) : effectif(D.classe);
  const total = autres.reduce((t, e) => t + (partage(e)[id] || 0), ici), cap = capSalle(id);
  const avec = autres.map(e => `${e.classe}${e.matiere ? ' (' + e.matiere + ')' : ''} ${e.debut}–${e.fin}`).join(', ');
  // détail précis : qui occupe la salle, combien chacun, combien de trop
  const det = [`${D.classe} ${ici} (${D.debut}–${D.fin})`].concat(autres.map(e => `${e.classe} ${partage(e)[id] || 0} (${e.debut}–${e.fin})`)).join(' + ');
  const trop = total - cap;
  return { ok: true, partagee: true, depasse: total > cap, total, cap, avec, det, trop, ids: [D.id].concat(autres.map(e => e.id)),
    r: `salle partagée avec ${avec} — ${total} étudiant(s) pour ${cap} place(s)${total > cap ? ` : capacité dépassée de ${trop} place(s) (${det} = ${total})` : ''}` };
}
function etatSurv(sid, D, salleId, win) {
  const s = surv(sid); if (!s) return { ok: false, r: 'surveillant retiré de la simulation' };
  const sa0 = D.salles.find(x => x.id === salleId);
  const [a0, a1] = win || (sa0 ? fen(sa0, sid, D) : [h2m(D.debut), h2m(D.fin)]);
  if (!(a1 > a0)) return { ok: false, r: 'horaires de relais en dehors de l\'épreuve' };
  const lib = win || (sa0 && sa0.cren && sa0.cren[sid]) ? ' sur ' + m2h(a0) + '–' + m2h(a1) : '';
  if (!dispoOk(s, D.jour, a0, a1)) return { ok: false, indispo: true, r: `⛔ surveillant indisponible ${libJour(D.jour)} ${m2h(a0)}–${m2h(a1)} (sa disponibilité : ${dispoTexte(s, D.jour)}) — à remplacer` };
  const autre = D.salles.find(sa => sa.id !== salleId && sa.surv.includes(sid) && ov(a0, a1, ...fen(sa, sid, D)));
  if (autre) return { ok: false, r: 'déjà en salle ' + salle(autre.id).num + ' sur ce créneau' };
  for (const e of S().epreuves) {
    if (e.id === D.id || e.jour !== D.jour) continue;
    const sa = e.salles.find(x => x.id !== salleId && x.surv.includes(sid) && ov(a0, a1, ...fen(x, sid, e)));
    if (sa) { const w = fen(sa, sid, e); return { ok: false, r: `déjà en salle ${salle(sa.id).num} (${e.classe} ${m2h(w[0])}–${m2h(w[1])})` }; }
  }
  return { ok: true };
}
function erreursEpreuve(D) {
  const err = [], a0 = h2m(D.debut), a1 = h2m(D.fin);
  if (!(a1 > a0)) err.push('L\'heure de fin doit être après l\'heure de début.');
  if (a0 < h0() || a1 > h1()) err.push(`L'épreuve sort de la plage horaire de la simulation (${S().hDebut}–${S().hFin}).`);
  if (D.jour >= S().nbJours) err.push('Jour hors de la semaine.');
  D.salles.forEach(sa => {
    if (!S().salles.some(s => s.id === sa.id)) err.push(`Salle ${salle(sa.id).num} : retirée de la simulation.`);
    const st = etatSalle(sa.id, D); if (!st.ok) err.push(`Salle ${salle(sa.id).num} : ${st.r}.`);
    sa.surv.forEach(sid => { const t = etatSurv(sid, D, sa.id); if (!t.ok) err.push(`${surv(sid) ? surv(sid).nom : sid} : ${t.r}.`); });
  });
  return err;
}
// Même classe sur deux épreuves en même temps : autorisé (oraux sur plusieurs créneaux) mais signalé
function simultanees(D) { const a0 = h2m(D.debut), a1 = h2m(D.fin); return S().epreuves.filter(e => e.id !== D.id && e.classe === D.classe && e.jour === D.jour && ov(a0, a1, h2m(e.debut), h2m(e.fin))); }
function alertesClasse(D) { return simultanees(D).map(e => `La classe a déjà « ${e.matiere || 'une épreuve'} » de ${e.debut} à ${e.fin} : deux épreuves en même temps (normal pour des oraux en plusieurs créneaux, sinon à corriger).`); }
function analyse() {
  const C = [], A = [], parEp = {};
  const add = (L, txt, ids, type) => { L.push({ txt, ids: ids || [], type }); (ids || []).forEach(i => { (parEp[i] = parEp[i] || { c: 0, a: 0 })[L === C ? 'c' : 'a']++; }); };
  const E = S().epreuves, vusSurcharge = new Set();
  E.forEach(ep => {
    const lab = `${ep.classe} · ${ep.matiere || 'épreuve'} (${libJour(ep.jour)} ${ep.debut}–${ep.fin})`;
    erreursEpreuve(ep).forEach(t => add(C, lab + ' — ' + t, [ep.id], 'conflit'));
    if (!ep.salles.length) add(A, lab + ' — aucune salle', [ep.id], 'sansSalle');
    ep.salles.forEach(sa => { const T = trous(sa, ep); if (!sa.surv.length) add(A, `${lab} — salle ${salle(sa.id).num} sans surveillant`, [ep.id], 'sansSurv');
      else if (T.length) add(A, `${lab} — salle ${salle(sa.id).num} non surveillée de ${libZ(T)}`, [ep.id], 'sansSurv'); });
    ep.salles.forEach(sa => { const st = etatSalle(sa.id, ep); const cle = st.partagee && sa.id + '|' + ep.jour + '|' + st.ids.slice().sort().join(',');
      if (st.partagee && st.depasse && !vusSurcharge.has(cle)) {
      vusSurcharge.add(cle); add(A, `⚠ Capacité dépassée — salle ${salle(sa.id).num} (${st.cap} places), ${libJour(ep.jour)} : ${st.det} = ${st.total} étudiants, soit ${st.trop} de trop. Passez une classe en « ½ groupe », ajoutez une salle ou déplacez une épreuve.`, st.ids, 'salleSurcharge'); } });
    const cap = ep.salles.reduce((t, sa) => t + capSalle(sa.id), 0), n = effectif(ep.classe);
    if (ep.salles.length && cap < n) add(A, `${lab} — ⚠ Capacité insuffisante : ${n} étudiants pour ${cap} places (${ep.salles.map(sa => 'salle ' + salle(sa.id).num + ' : ' + capSalle(sa.id)).join(', ')}), soit ${n - cap} étudiant(s) sans place. Ajoutez une salle ou des bureaux (📐 Disposition).`, [ep.id], 'capacite');
    simultanees(ep).filter(e => e.id > ep.id).forEach(e => add(A, `${ep.classe} — deux épreuves en même temps le ${libJour(ep.jour)} : « ${ep.matiere || 'épreuve'} » ${ep.debut}–${ep.fin} et « ${e.matiere || 'épreuve'} » ${e.debut}–${e.fin}`, [ep.id, e.id], 'classeSimult'));
  });
  // dédoublonnage des conflits vus des deux côtés
  const vus = new Set(), CC = C.filter(c => { if (vus.has(c.txt)) return false; vus.add(c.txt); return true; });
  (S().classes || []).forEach(c => { if (!E.some(e => e.classe === c.classe)) A.push({ txt: `${c.classe} — aucune épreuve planifiée`, ids: [], type: 'classeVide' }); });
  return { conflits: CC, alertes: A, parEp };
}

/* ---------- styles ---------- */
function css() {
  if ($('exsimCss')) return;
  const st = document.createElement('style'); st.id = 'exsimCss';
  st.textContent = `
  .ex-ov{position:fixed;inset:0;z-index:9990;background:#f3f6fb;display:flex;flex-direction:column;font-family:'Plus Jakarta Sans',Inter,system-ui,sans-serif;color:#0e1a2b;font-size:14px}
  .ex-top{display:flex;flex-wrap:wrap;align-items:center;gap:14px;padding:20px 40px;background:#fff;border-bottom:1px solid #e6ecf4}
  .ex-top h2{margin:0;font-size:21px;font-weight:800;color:#1A4E8A;letter-spacing:-.01em}.ex-top h2 small{display:block;margin-top:5px;font-size:12.5px;color:#7d8a9c;font-weight:600}
  .ex-badge{font-size:12px;font-weight:800;padding:7px 13px;border-radius:999px;white-space:nowrap}
  .ex-b{height:40px;padding:0 16px;border-radius:12px;border:1px solid #dfe6f0;background:#fff;font-weight:700;font-size:13px;font-family:inherit;color:#334155;cursor:pointer;white-space:nowrap;display:inline-flex;align-items:center;gap:8px;transition:background .15s,box-shadow .15s}
  .ex-b:hover{background:#f5f8fc;box-shadow:0 6px 16px -10px rgba(14,26,43,.35)}
  .ex-b.pri{background:#1A4E8A;border-color:#1A4E8A;color:#fff}.ex-b.ora{background:#F26522;border-color:#F26522;color:#fff}.ex-b.vio{background:#6d28d9;border-color:#6d28d9;color:#fff}
  .ex-b.pri:hover,.ex-b.ora:hover,.ex-b.vio:hover{filter:brightness(1.07)}
  .ex-b.red{color:#dc2626}.ex-b.sm{height:32px;padding:0 12px;font-size:12px;border-radius:10px}.ex-b:disabled{opacity:.45;cursor:not-allowed;box-shadow:none}
  .ex-tabs{display:flex;gap:6px;padding:12px 40px;background:#fff;border-bottom:1px solid #e6ecf4;overflow-x:auto}
  .ex-tab{display:inline-flex;align-items:center;gap:9px;padding:8px 16px 8px 8px;border:0;border-radius:999px;background:none;font-weight:700;font-size:13px;font-family:inherit;color:#64748b;cursor:pointer;white-space:nowrap;transition:background .15s}
  .ex-tab:hover{background:#f3f6fb}
  .ex-tab .k{width:26px;height:26px;border-radius:50%;background:#eef2f8;color:#64748b;display:inline-flex;align-items:center;justify-content:center;font-size:12px;font-weight:800}
  .ex-tab.on{background:#1A4E8A;color:#fff}.ex-tab.on .k{background:#F26522;color:#fff}
  .ex-tab .n{font-size:11px;font-weight:800;opacity:.65}
  .ex-body{flex:1;overflow:auto;padding:36px 40px 70px}
  .ex-body>*{max-width:1440px;margin-left:auto;margin-right:auto}
  .ex-card{background:#fff;border:1px solid #e6ecf4;border-radius:20px;padding:26px 28px;margin-bottom:24px;box-shadow:0 1px 2px rgba(14,26,43,.04),0 14px 34px -26px rgba(14,26,43,.35)}
  .ex-card h3{margin:0 0 18px;font-size:12px;font-weight:800;letter-spacing:.08em;text-transform:uppercase;color:#8a97a8}
  .ex-body label.l{display:block;font-size:11px;font-weight:800;letter-spacing:.07em;text-transform:uppercase;color:#94a3b8;margin:20px 0 8px}
  .ex-body input[type=text],.ex-body input[type=date],.ex-body input[type=number],.ex-body select,.ex-body textarea{width:100%;height:44px;border:1px solid #dfe6f0;border-radius:12px;padding:0 14px;font-weight:600;font-size:14px;font-family:inherit;background:#fff;color:#0e1a2b;transition:border-color .15s,box-shadow .15s}
  .ex-body input:focus,.ex-body select:focus{outline:none;border-color:#1A4E8A;box-shadow:0 0 0 4px rgba(26,78,138,.12)}
  .ex-aide{font-size:13px;color:#64748b;line-height:1.65;margin:0 0 16px}
  .ex-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(240px,1fr));gap:16px 18px}
  .ex-pas{display:flex;flex-wrap:wrap;gap:10px}
  .ex-pill{height:40px;padding:0 18px;border-radius:999px;border:1px solid #dfe6f0;background:#fff;font-weight:700;font-size:13px;font-family:inherit;color:#334155;cursor:pointer}
  .ex-pill.on{background:#1A4E8A;border-color:#1A4E8A;color:#fff}.ex-pill:disabled{opacity:.5;cursor:not-allowed}
  .ex-add{display:grid;grid-template-columns:repeat(auto-fit,minmax(380px,1fr));gap:20px}
  .ex-addc{background:#f8fafd;border:1px solid #e6ecf4;border-radius:16px;padding:22px}
  .ex-addt{font-weight:800;color:#1A4E8A;font-size:15px;margin-bottom:6px}
  .ex-row{display:flex;gap:10px;align-items:center}.ex-row input{flex:1;min-width:0}
  .ex-sect{display:flex;align-items:center;gap:12px;flex-wrap:wrap;margin-bottom:24px}
  .ex-chip{display:inline-flex;align-items:center;gap:6px;padding:6px 12px;border-radius:999px;font-size:12px;font-weight:700;background:#eef2f8;color:#334155;margin:3px 4px 3px 0}
  .ex-chip.bad{background:#fee2e2;color:#b91c1c}.ex-rel{display:inline-flex;align-items:center;gap:4px;background:#fff7ed;color:#c2410c;border-radius:999px;padding:1px 8px;font-size:11px}
  .ex-hsel{height:24px!important;width:auto!important;padding:0 4px!important;font-size:11px!important;border-radius:6px!important}
  .ex-sug{margin-top:6px;padding:8px 10px;border-radius:10px;background:#fffbeb;border:1px solid #fde68a;font-size:12px}.ex-sug .t{font-weight:800;color:#92400e;margin-bottom:2px}
  .ex-sug .z{margin-top:4px;color:#334155}.ex-sug .p{display:flex;align-items:center;gap:8px;justify-content:space-between;margin-top:4px;padding:4px 6px;background:#fff;border-radius:8px}.ex-sug .p.ko{color:#b91c1c;font-weight:700;background:#fef2f2}
  .ex-sug .ex-b.sm{height:26px}.ex-chip button{border:0;background:none;cursor:pointer;color:inherit;font-weight:800;padding:0 0 0 2px;font-size:14px}
  .ex-tbl{width:100%;border-collapse:separate;border-spacing:0;font-size:13.5px}
  .ex-tbl th{text-align:left;font-size:11px;text-transform:uppercase;letter-spacing:.06em;color:#7d8a9c;padding:12px 14px;border-bottom:1px solid #e6ecf4;background:#f8fafd}
  .ex-tbl th:first-child{border-top-left-radius:12px}.ex-tbl th:last-child{border-top-right-radius:12px}
  .ex-tbl td{padding:14px;border-bottom:1px solid #eff3f8;vertical-align:top;line-height:1.55}
  .ex-tbl tbody tr:hover td{background:#fafcff}
  .ex-pct td{vertical-align:middle!important;padding-top:4px!important;padding-bottom:4px!important}
  .ex-seat.autre{opacity:.32;filter:grayscale(1)}
  .ex-pc{font-family:inherit;font-size:12px;border:1px solid #cbd5e1;background:#fff;border-radius:8px;padding:4px 9px;cursor:pointer;color:#334155;white-space:nowrap}.ex-pc:disabled{cursor:default}.ex-pc b{color:#1A4E8A;font-size:13px}.ex-pc.chg{background:#fff7ed;border-color:#fdba74}.ex-pc.abs{background:#fee2e2;border-color:#fca5a5;color:#991b1b;font-weight:700}.ex-pc.sans{background:#fffbeb;border-color:#fcd34d;color:#b45309;font-weight:700;cursor:default}
  .ex-pcg{display:inline-flex;gap:3px;align-items:center}.ex-pcx{border:none;background:none;cursor:pointer;font-size:11px;opacity:.35;padding:2px}.ex-pcx:hover,.ex-pcx:focus{opacity:1}
  .ex-dc{cursor:pointer;border-radius:10px;padding:9px 10px;font-size:12px;font-weight:700;text-align:center;transition:transform .1s}
  .ex-dc:hover{transform:translateY(-1px)}
  .ex-dc.full{background:#ecfdf5;color:#047857}.ex-dc.part{background:#fffbeb;color:#b45309}.ex-dc.abs{background:#f1f5f9;color:#94a3b8;text-decoration:line-through}
  .ex-dc.sel{outline:2px solid #F26522;outline-offset:1px}
  .ex-q{font-size:12px;font-weight:800;color:#1A4E8A;margin:14px 0 8px}.ex-q span{font-weight:600;color:#64748b}
  .ex-opts{display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:8px}
  .ex-opt{display:flex;gap:10px;align-items:flex-start;text-align:left;padding:10px 12px;border:2px solid #e2e8f0;border-radius:12px;background:#fff;cursor:pointer;font-family:inherit;transition:border-color .15s,background .15s}
  .ex-opt:hover{border-color:#cbd5e1}.ex-opt.on{border-color:#F26522;background:#fff7ed}
  .ex-opt .ico{font-size:20px;line-height:1}.ex-opt b{display:block;font-size:13px;color:#1e293b}.ex-opt small{display:block;font-size:11px;color:#64748b;margin-top:2px}
  .ex-plage{display:flex;flex-wrap:wrap;align-items:center;gap:8px;font-size:13px;font-weight:700;color:#334155;margin-top:6px;padding:6px 10px;border-radius:10px}
  .ex-plage.pres{background:#ecfdf5}.ex-plage.abs{background:#fef2f2}.ex-plage .lbl{min-width:84px}.ex-plage input{width:120px;height:34px}
  .ex-res{margin-top:12px;padding:10px 12px;border-radius:10px;background:#f8fafc;border:1px solid #e2e8f0;font-size:13px;color:#334155}.ex-res.warn{background:#fffbeb;border-color:#fde68a;color:#b45309;font-weight:700}
  .ex-lock{background:#fff7ed;border:1px solid #fed7aa;color:#9a3412;border-radius:14px;padding:14px 18px;font-size:13.5px;font-weight:600;margin-bottom:24px}
  .ex-edt{display:flex;gap:24px;align-items:flex-start}
  .ex-cls{width:190px;flex-shrink:0}.ex-cls .it{display:flex;align-items:center;gap:10px;padding:12px 14px;border-radius:14px;cursor:pointer;font-size:13px;font-weight:700;border:1px solid transparent;margin-bottom:6px;transition:background .15s}
  .ex-cls .it:hover{background:#fff}.ex-cls .it.on{background:#fff;border-color:#dfe6f0;box-shadow:0 8px 20px -14px rgba(14,26,43,.45)}
  .ex-dot{width:11px;height:11px;border-radius:4px;flex-shrink:0;display:inline-block}
  .ex-cal{flex:1;min-width:0;background:#fff;border:1px solid #e6ecf4;border-radius:20px;padding:22px 20px;overflow-x:auto;box-shadow:0 14px 34px -26px rgba(14,26,43,.35)}
  .ex-calg{display:grid;min-width:680px}
  .ex-calh{font-size:12.5px;font-weight:800;color:#1A4E8A;text-align:center;padding:4px 0 14px}
  .ex-col{position:relative;border-left:1px solid #e6ecf4;cursor:copy;transition:background-color .12s}
  .ex-col.ro{cursor:default}.ex-col.drop{background-color:#fff4ec!important}
  .ex-tcol{position:relative}.ex-tcol span{position:absolute;right:8px;font-size:10.5px;color:#94a3b8;font-weight:700;transform:translateY(-50%)}
  .ex-blk{position:absolute;left:4px;right:4px;border-radius:10px;padding:6px 8px;font-size:11.5px;line-height:1.35;overflow:hidden;cursor:grab;border-left:4px solid;box-shadow:0 6px 14px -10px rgba(14,26,43,.6);touch-action:none;user-select:none}
  .ex-blk b{display:block;font-size:12px}.ex-blk.err{outline:2px solid #dc2626}.ex-blk.warn{outline:2px dashed #f59e0b}.ex-blk.sel{outline:3px solid #F26522;z-index:3}
  .ex-blk.ghost{opacity:.45;pointer-events:none;border-left-style:dashed}.ex-blk.dragging{opacity:.3}
  .ex-ghost{position:fixed!important;z-index:10002;pointer-events:none;box-shadow:0 22px 44px -14px rgba(14,26,43,.55);opacity:.95;cursor:grabbing}
  .ex-gt{font-size:10.5px;font-weight:800;color:#F26522;margin-bottom:2px}
  .ex-form{position:fixed;top:0;right:0;bottom:0;width:460px;max-width:94vw;overflow-y:auto;z-index:9995;background:#f3f6fb;padding:16px;box-shadow:-24px 0 48px -24px rgba(14,26,43,.45);border-left:1px solid #e6ecf4}.ex-form:empty{display:none}
  .ex-dupb{position:absolute;top:4px;right:4px;width:22px;height:22px;border-radius:7px;border:1px solid #dfe6f0;background:#fff;font-size:12px;line-height:1;cursor:pointer;opacity:0;transition:opacity .15s;padding:0}.ex-blk:hover .ex-dupb{opacity:1}
  .ex-srow{border:1px solid #e6ecf4;border-radius:14px;padding:12px 14px;margin-bottom:10px;font-size:13px}
  .ex-srow.off{opacity:.55;background:#f8fafc}.ex-srow.bad{border-color:#fca5a5;background:#fef2f2}
  .ex-err{background:#fef2f2;border:1px solid #fecaca;color:#b91c1c;border-radius:12px;padding:12px 14px;font-size:12.5px;font-weight:600;margin:14px 0;line-height:1.6}
  .ex-warn{background:#fffbeb;border:1px solid #fde68a;color:#92400e;border-radius:12px;padding:12px 14px;font-size:12.5px;font-weight:600;margin:14px 0;line-height:1.6}
  .ex-ok{background:#ecfdf5;border:1px solid #a7f3d0;color:#047857;border-radius:12px;padding:12px 14px;font-size:13px;font-weight:600;margin:0 0 24px}
  .ex-tl{display:grid;grid-template-columns:200px 1fr;align-items:center;border-bottom:1px solid #f1f5f9}
  .ex-tl .lb{font-size:12.5px;font-weight:700;padding:8px 12px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
  .ex-tl .tr{position:relative;height:40px;background:repeating-linear-gradient(90deg,transparent 0,transparent calc(var(--h) - 1px),#eef2f8 calc(var(--h) - 1px),#eef2f8 var(--h))}
  .ex-tl .bk{position:absolute;top:6px;bottom:6px;border-radius:8px;font-size:11.5px;font-weight:700;padding:4px 8px;overflow:hidden;white-space:nowrap;text-overflow:ellipsis;border-left:3px solid;cursor:pointer}
  .ex-tl .na{position:absolute;top:0;bottom:0;background:repeating-linear-gradient(45deg,#e2e8f0 0,#e2e8f0 3px,transparent 3px,transparent 7px)}
  .ex-kpi{display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:16px;margin-bottom:24px}
  .ex-kpi div{background:#f8fafd;border:1px solid #e6ecf4;border-radius:16px;padding:18px 20px}.ex-kpi b{display:block;font-size:24px;color:#0e1a2b}.ex-kpi span{font-size:12px;color:#7d8a9c;font-weight:700}
  .ex-plan{position:relative;background:#fff;border:3px solid #1A4E8A;border-radius:8px;margin:18px 0}
  .ex-seat{position:absolute;border-radius:6px;border:1.5px solid #cbd5e1;background:#fff;font-size:9.5px;line-height:1.2;padding:2px 4px;overflow:hidden;border-left-width:5px}
  .ex-seat i{font-style:normal;color:#94a3b8;font-weight:800}.ex-seat.vide{background:#f8fafc;border-style:dashed}.ex-seat.bad{border-color:#dc2626;background:#fef2f2}.ex-seat.dropok{outline:3px solid #6d28d9;outline-offset:1px}
  .ex-seat.tt{background:#fef9c3;border-color:#eab308}.ex-tt{background:#facc15;color:#713f12;border-radius:3px;padding:0 3px;font-size:9px}
  .ex-msg{position:fixed;left:50%;bottom:26px;transform:translateX(-50%);z-index:10003;padding:12px 20px;border-radius:14px;color:#fff;font-weight:700;font-size:13.5px;box-shadow:0 14px 34px -12px rgba(0,0,0,.45);max-width:90vw}
  .ex-ov .gap-2{gap:12px}.ex-ov .mb-3{margin-bottom:20px}.ex-ov .mt-3{margin-top:20px}.ex-ov .mt-2{margin-top:12px}.ex-ov .text-xs{font-size:12px}
  `;
  document.head.appendChild(st);
}
function msg(t, ok = true) {
  const old = $('exMsg'); if (old) old.remove();
  const d = document.createElement('div'); d.id = 'exMsg'; d.className = 'ex-msg'; d.style.background = ok ? '#059669' : '#dc2626'; d.textContent = t;
  document.body.appendChild(d); setTimeout(() => d.remove(), ok ? 4200 : Math.min(15000, Math.max(6000, String(t).length * 45)));   // erreurs : le temps de les lire
}

/* ---------- liste des simulations (onglet Simulations) ---------- */
async function liste() {
  const box = $('exsimListe'); if (!box) return;
  box.innerHTML = '<p class="text-center text-gray-400 py-10">Chargement des simulations…</p>';
  const r = await lire({ op: 'liste' });
  if (!r.success) { box.innerHTML = `<p class="text-red-600 font-bold">${esc(r.message)}</p>`; return; }
  X.ecriture = !!r.ecriture;
  const bt = $('btnExsimNew'); if (bt) bt.classList.toggle('hidden', !X.ecriture);
  if (!r.data.length) { box.innerHTML = `<div class="text-center text-gray-400 py-14 bg-white rounded-2xl border border-gray-100"><div class="text-4xl mb-2">🧪</div><p class="font-bold text-gray-500">Aucune simulation d'examens</p><p class="text-sm mt-1">Créez une simulation : surveillants et disponibilités, classes, salles, puis l'emploi du temps de chaque classe.</p></div>`; return; }
  box.innerHTML = '<div class="space-y-3">' + r.data.map(s => {
    const st = s.optim ? ['✨ Optimisée', '#6d28d9', '#f5f3ff'] : s.statut === 'terminee' ? ['✅ Semaine terminée', '#047857', '#ecfdf5'] : ['🛠 En construction', '#b45309', '#fffbeb'];
    let sem = '—'; if (s.lundi) { const d = new Date(s.lundi + 'T12:00:00'); sem = 'Semaine du ' + d.toLocaleDateString('fr-FR', { day: '2-digit', month: 'long', year: 'numeric' }); }
    return `<div class="bg-white rounded-2xl border border-gray-100 shadow-sm p-5 flex flex-wrap gap-4 justify-between items-center">
      <div><div class="flex items-center gap-2 flex-wrap"><h3 class="text-lg font-black text-[#1A4E8A]">${esc(s.titre || 'Sans titre')}</h3>
        <span style="background:${st[2]};color:${st[1]}" class="text-xs font-black px-2 py-0.5 rounded-full">${st[0]}</span></div>
        <div class="flex gap-4 mt-1 text-sm text-gray-500 flex-wrap"><span>📅 ${esc(sem)}</span><span>🎓 ${s.nbClasses} classe(s)</span><span>🏫 ${s.nbSalles} salle(s)</span><span>👁 ${s.nbSurv} surveillant(s)</span><span>📝 ${s.nbEpreuves} épreuve(s)</span></div>
        <div class="text-xs text-gray-400 mt-1">Mis à jour le ${esc(s.maj)}${s.par ? ' par ' + esc(s.par) : ''}</div></div>
      <div class="flex gap-2 flex-wrap"><button class="btn-primary text-xs py-1" onclick="EXSIM.ouvrir('${esc(s.id)}')">Ouvrir</button>
        ${X.ecriture ? `<button class="btn-ghost text-xs py-1" onclick="EXSIM.dupliquer('${esc(s.id)}')">⧉ Dupliquer</button><button class="btn-danger text-xs py-1" onclick="EXSIM.supprimer('${esc(s.id)}','${esc(s.titre).replace(/&#39;/g, '')}')">🗑</button>` : ''}</div></div>`;
  }).join('') + '</div>';
}
function lundiProchain() { const d = new Date(); d.setHours(12, 0, 0, 0); d.setDate(d.getDate() + ((8 - d.getDay()) % 7 || 7)); return d.toISOString().slice(0, 10); }
function normaliser(o) {
  const s = Object.assign({ titre: '', lundi: lundiProchain(), nbJours: 5, hDebut: '08:00', hFin: '18:00', pas: 15, dureeDefaut: 120, statut: 'brouillon', surveillants: [], classes: [], salles: [], epreuves: [], optim: null }, o || {});
  s.epreuves.forEach(e => { e.salles = (e.salles || []).map(sa => Object.assign({ id: sa.id, surv: sa.surv || [] }, sa.cren && Object.keys(sa.cren).length ? { cren: sa.cren } : {}, sa.n != null && sa.n !== '' ? { n: +sa.n || 0 } : {})); e.jour = +e.jour || 0; });
  s.surveillants.forEach(v => { v.dispo = v.dispo || {}; });
  s.backup = Array.isArray(s.backup) ? s.backup : [];
  s.roles = Array.isArray(s.roles) ? s.roles : [];
  return s;
}
async function nouveau() {
  try { await chargerRef(true); const l = await lire({ op: 'liste' }); X.ecriture = !!(l && l.ecriture); } catch (e) { toast(e.message, false); return; }
  if (!X.ecriture) { toast('Création réservée au personnel.', false); return; }
  X.id = null; X.version = ''; X.dirty = false; X.prmOptim = null; X.suivi = {}; X.S = normaliser(Object.assign({ titre: 'Examens blancs — ' }, rolesDefPoste() ? { rolesDef: rolesDefPoste() } : {}));
  ouvrirUI('params');
}
async function ouvrir(id) {
  try {
    const [r] = await Promise.all([lire({ op: 'get', id }), chargerRef(true)]);
    if (!r.success) { toast(r.message, false); return; }
    X.id = r.id; X.version = r.version; X.ecriture = !!r.ecriture; X.dirty = false; X.prmOptim = null; X.S = normaliser(r.sim);
    if (X.S.preaudit && X.S.preaudit.prm) X.prmOptim = X.S.preaudit.prm;
    await chargerSuivi();
    ouvrirUI(X.S.epreuves.length ? 'globale' : 'params');
  } catch (e) { toast(e.message, false); }
}
async function dupliquer(id) {
  const r = await lire({ op: 'get', id }); if (!r.success) { toast(r.message, false); return; }
  try { await chargerRef(true); } catch (e) { toast(e.message, false); return; }
  const s = normaliser(r.sim); s.titre += ' (copie)'; s.statut = 'brouillon'; s.optim = null; s.preaudit = null;
  s.epreuves.forEach(e => { e.formateurs = e.formateurs || []; });
  X.id = null; X.version = ''; X.prmOptim = null; X.suivi = {}; X.S = s; X.dirty = true; ouvrirUI('params');
}
async function supprimer(id, titre) {
  if (!confirm(`Supprimer définitivement la simulation « ${titre} » ?`)) return;
  const r = await api('exsim', { op: 'supprimer', id }); if (!r.success) { toast(r.message, false); return; }
  toast('Simulation supprimée ✓'); liste();
}

/* ---------- fenêtre principale ---------- */
const ONGLETS = [['params', 'Paramètres'], ['surv', 'Surveillants'], ['classes', 'Classes'], ['salles', 'Salles'], ['edt', 'Emplois du temps'], ['suivi', 'Suivi & sujets'], ['globale', 'Vue globale'], ['etats', 'États & exports'], ['plans', 'Plans de classe'], ['optim', 'Optimisation & plans']];
function ouvrirUI(onglet) {
  css(); fermerUI(true);
  const o = document.createElement('div'); o.className = 'ex-ov'; o.id = 'exOv';
  o.innerHTML = '<div class="ex-top" id="exTop"></div><div class="ex-tabs" id="exTabs"></div><div class="ex-body" id="exBody"></div>';
  document.body.appendChild(o); document.body.style.overflow = 'hidden';
  X.onglet = onglet; X.draft = null; X.prop = (!S().optim && S().preaudit && S().preaudit.prop) || null; X.propAlt = null; X.propModif = false; X.planSel = null; X.dispoEdit = null; X.roleEdit = null;
  X.classeSel = (S().classes[0] || {}).classe || null;
  document.addEventListener('keydown', raccourcis); window.addEventListener('beforeunload', avantQuitter);
  rendre();
}
function avantQuitter(e) { if (X.dirty) { e.preventDefault(); e.returnValue = ''; } }
function raccourcis(e) { if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's' && $('exOv')) { e.preventDefault(); enregistrer(); } }
function fermerUI(force) {
  if (!force && X.dirty && !confirm('Des modifications ne sont pas enregistrées. Fermer quand même ?')) return;
  const o = $('exOv'); if (o) o.remove(); document.body.style.overflow = '';
  document.removeEventListener('keydown', raccourcis); window.removeEventListener('beforeunload', avantQuitter);
  if (!force) { X.dirty = false; liste(); }
}
function modifie() { X.dirty = true; rendreTop(); }
// toute retouche du pré-audit / de la proposition (glisser, surveillants, salles, plan type…) est à enregistrer avec la simulation ;
// optimisation appliquée : enregistrement automatique
function propTouchee() { if (S().optim && !vueEDT()) srcPlan('optim'); modifie(); if (S().optim) { clearTimeout(X._svPlan); X._svPlan = setTimeout(() => enregistrer(), 1500); } else if (X.prop) X.propModif = true; }
function rendre() { rendreTop(); rendreTabs(); rendreCorps(); }
function rendreTop() {
  const s = S(), an = analyse(), t = $('exTop'); if (!t) return;
  const st = s.optim ? ['✨ Optimisée', '#6d28d9', '#f5f3ff'] : s.statut === 'terminee' ? ['✅ Semaine terminée', '#047857', '#ecfdf5'] : ['🛠 En construction', '#b45309', '#fffbeb'];
  t.innerHTML = `<h2>🧪 ${esc(s.titre || 'Nouvelle simulation')}<small>${s.lundi ? 'Semaine du ' + esc(dateJour(0)) + ' au ' + esc(dateJour(s.nbJours - 1)) : 'Semaine à définir'} · ${s.classes.length} classe(s) · ${s.salles.length} salle(s) · ${s.surveillants.length} surveillant(s) · ${s.epreuves.length} épreuve(s)</small></h2>
    <span class="ex-badge" style="background:${st[2]};color:${st[1]}">${st[0]}</span>
    ${an.conflits.length ? `<button class="ex-b sm red" onclick="EXSIM.onglet('globale')">⛔ ${an.conflits.length} conflit(s)</button>` : '<span class="text-xs font-bold text-emerald-700">✓ Aucun conflit</span>'}
    ${an.alertes.length ? `<button class="ex-b sm" style="color:#b45309" onclick="EXSIM.onglet('globale')">⚠ ${an.alertes.length} point(s) d'attention</button>` : ''}
    ${s.classes.length ? `<button class="ex-b sm" style="background:#fef9c3;border-color:#eab308;color:#713f12" title="Sélectionner les étudiants en tiers temps" onclick="EXSIM.onglet('classes')">⏱ ${Object.keys(s.tt || {}).length} TT</button>${Object.keys(s.absents || {}).length ? `<button class="ex-b sm" style="background:#fee2e2;border-color:#dc2626;color:#7f1d1d" onclick="EXSIM.onglet('classes')">🚫 ${Object.keys(s.absents).length} absent(s)</button>` : ''}` : ''}
    <span style="flex:1"></span>
    ${X.dirty ? '<span class="text-xs font-bold text-orange-600">● Non enregistré</span>' : ''}
    ${X.ecriture ? (s.statut === 'terminee' ? '<button class="ex-b" onclick="EXSIM.rouvrir()">🔓 Rouvrir la semaine</button>' : '<button class="ex-b" style="color:#047857" onclick="EXSIM.terminer()">✅ Terminer la semaine</button>') : ''}
    ${X.ecriture ? '<button class="ex-b pri" id="exSave" onclick="EXSIM.enregistrer()">💾 Enregistrer</button>' : ''}
    <button class="ex-b" onclick="EXSIM.fermer()">Fermer</button>`;
}
function rendreTabs() {
  const s = S(), n = { surv: s.surveillants.length, classes: s.classes.length, salles: s.salles.length, edt: s.epreuves.length, suivi: s.epreuves.length ? nbManquants() || null : null };
  $('exTabs').innerHTML = ONGLETS.map(([k, l], i) => `<button class="ex-tab ${X.onglet === k ? 'on' : ''}" onclick="EXSIM.onglet('${k}')"><span class="k">${i + 1}</span>${l}${n[k] != null ? `<span class="n">${n[k]}</span>` : ''}${k === 'optim' && s.statut !== 'terminee' ? ' 🔒' : ''}</button>`).join('');
}
function onglet(k) { X.onglet = k; if (k !== 'edt') X.draft = null; rendreTabs(); rendreCorps(); $('exBody').scrollTop = 0; }
function rendreCorps() {
  const b = $('exBody'); if (!b) return;
  const f = { params: vParams, surv: vSurv, classes: vClasses, salles: vSalles, edt: vEdt, suivi: vSuivi, globale: vGlobale, etats: vEtats, plans: vPlansEDT, optim: vOptim }[X.onglet];
  b.innerHTML = (lecture() && ['params', 'surv', 'classes', 'salles', 'edt'].includes(X.onglet)
    ? `<div class="ex-lock">${X.ecriture ? '🔒 La semaine est terminée : lecture seule. Cliquez sur « Rouvrir la semaine » pour la modifier' + (S().optim ? ' (l\'optimisation et les plans de classe seront alors effacés).' : '.') : '👁 Consultation seule.'}</div>` : '') + f();
}

/* ---------- 1. Paramètres ---------- */
function vParams() {
  const s = S(), ro = lecture() ? 'disabled' : '';
  const heures = []; for (let m = 6 * 60; m <= 22 * 60; m += 15) heures.push(m2h(m));
  const PAS = [[5, '5 min'], [10, '10 min'], [15, '15 min'], [20, '20 min'], [30, '30 min'], [45, '45 min'], [60, '1 heure']];
  const DUREES = [60, 90, 120, 150, 180, 210, 240, 270, 300, 330, 360];
  return `<div class="ex-card" style="max-width:1000px"><h3>Simulation</h3>
    <label class="l" style="margin-top:0">Titre</label><input type="text" ${ro} value="${esc(s.titre)}" oninput="EXSIM.set('titre',this.value)" placeholder="ex : Examens blancs — session 2">
    <div class="ex-grid">
      <div><label class="l">Semaine (lundi)</label><input type="date" ${ro} value="${esc(s.lundi)}" onchange="EXSIM.setLundi(this.value)"></div>
      <div><label class="l">Jours</label><select ${ro} onchange="EXSIM.setJours(+this.value)"><option value="5" ${s.nbJours === 5 ? 'selected' : ''}>Lundi → vendredi</option><option value="6" ${s.nbJours === 6 ? 'selected' : ''}>Lundi → samedi</option></select></div>
      <div><label class="l">Début de journée</label><select ${ro} onchange="EXSIM.set('hDebut',this.value,true)">${heures.map(h => `<option ${h === s.hDebut ? 'selected' : ''}>${h}</option>`).join('')}</select></div>
      <div><label class="l">Fin de journée</label><select ${ro} onchange="EXSIM.set('hFin',this.value,true)">${heures.map(h => `<option ${h === s.hFin ? 'selected' : ''}>${h}</option>`).join('')}</select></div>
    </div></div>
  <div class="ex-card" style="max-width:1000px"><h3>Horaires des épreuves</h3>
    <p class="ex-aide">Le <b>pas</b> fixe la précision des heures de début et de fin proposées, ainsi que l'aimantation lors d'un clic ou d'un glisser-déposer dans le calendrier.</p>
    <div class="ex-pas">${PAS.map(([v, l]) => `<button class="ex-pill ${+s.pas === v ? 'on' : ''}" ${ro} onclick="EXSIM.set('pas',${v},true)">${l}</button>`).join('')}</div>
    <div class="ex-grid" style="margin-top:6px"><div><label class="l">Durée proposée pour une nouvelle épreuve</label><select ${ro} onchange="EXSIM.set('dureeDefaut',+this.value)">${DUREES.map(d => `<option value="${d}" ${+s.dureeDefaut === d ? 'selected' : ''}>${Math.floor(d / 60)} h${d % 60 ? ' ' + String(d % 60).padStart(2, '0') : ''}</option>`).join('')}</select></div></div></div>
  <div class="ex-card" style="max-width:1000px"><h3>Encadrement</h3>
    <p class="ex-aide" style="margin:0">Règle appliquée : <b>un surveillant par salle</b>. Une épreuve ne peut être validée que si elle a au moins une salle, et chaque salle au moins un surveillant (vous pouvez en ajouter plusieurs).</p></div>
  <div class="ex-card" style="max-width:1000px"><h3>Comment ça marche</h3><ol style="margin:0;padding-left:20px;font-size:13.5px;line-height:2;color:#334155">
      <li><b>Surveillants</b> : ajoutez-les (prénom et nom libres, ou depuis le personnel) et réglez leurs disponibilités — par défaut, toute la semaine.</li>
      <li><b>Classes</b> et <b>Salles</b> : cochez les classes concernées et les locaux disponibles.</li>
      <li><b>Emplois du temps</b> : cliquez dans le calendrier pour créer une épreuve ; faites glisser une épreuve pour la déplacer sur un autre jour ou un autre horaire. Seules les salles libres et les surveillants disponibles sont proposés.</li>
      <li><b>Vue globale</b> et <b>États</b> : contrôlez la semaine par salle, par classe et par surveillant, puis exportez en Excel ou en PDF.</li>
      <li><b>Terminer la semaine</b> (aucun conflit) débloque l'<b>optimisation</b> : regroupement des classes, mélange nominatif des étudiants et plans de classe.</li></ol></div>`;
}
function set(k, v, rer) { if (lecture()) return; S()[k] = v; modifie(); if (k === 'titre') rendreTop(); if (rer) rendreCorps(); }
function setLundi(v) { if (!v) return; const d = new Date(v + 'T12:00:00'), w = d.getDay(); d.setDate(d.getDate() - (w === 0 ? 6 : w - 1)); S().lundi = d.toISOString().slice(0, 10); modifie(); rendreCorps(); }
function setJours(n) {
  const hors = S().epreuves.filter(e => e.jour >= n);
  if (hors.length && !confirm(`${hors.length} épreuve(s) sont planifiées le samedi et seront supprimées. Continuer ?`)) { rendreCorps(); return; }
  S().epreuves = S().epreuves.filter(e => e.jour < n); S().nbJours = n; modifie(); rendreTabs(); rendreCorps();
}

/* ---------- 2. Surveillants & disponibilités ---------- */
/* ----- rôles des surveillants : backup (s.backup) et autres rôles (s.roles = [{ id, nom, role, jour, demi }]) -----
   Un rôle est indicatif : il n'empêche pas de surveiller. Modifiable même semaine terminée, comme les backups. */
const ROLES = [['Backup', '🛟', 'À appeler si un surveillant fait défaut'], ['Responsable de session', '⭐', 'Référent, décisions et incidents'], ['Accueil et émargement', '📝', 'Accueil des étudiants, listes de présence'],
  ['Sujets et copies', '📄', 'Distribution des sujets, ramassage des copies'], ['Couloirs et pauses', '🚶', 'Circulation, accompagnement aux toilettes'], ['Tiers-temps', '⏱️', 'Suivi des étudiants en temps majoré'], ['Logistique', '🔧', 'Salles, matériel, imprimante']];
/* Liste personnalisable : s.rolesDef = [{ nom, ico, desc, coul, occ }] (occ : ne peut pas surveiller en même temps).
   « Backup » reste toujours en tête. La dernière liste enregistrée sur ce poste sert de départ aux nouvelles simulations. */
const ROLE_COUL = '#6d28d9', BK_COUL = '#0e7490', CLE_ROLES = 'hecg_exsim_roles';
const rolesBase = () => ROLES.map(x => ({ nom: x[0], ico: x[1], desc: x[2] }));
function rolesCat() {
  const L = Array.isArray(S().rolesDef) && S().rolesDef.length ? S().rolesDef.slice() : rolesBase(), bk = L.findIndex(x => x.nom === 'Backup');
  L.unshift(bk < 0 ? rolesBase()[0] : L.splice(bk, 1)[0]);
  (S().roles || []).forEach(q => { if (!L.some(x => x.nom === q.role)) L.push({ nom: q.role, ico: '🏷️', desc: '' }); });
  return L;
}
const defRole = n => rolesCat().find(x => x.nom === n) || { nom: n };
const icoRole = n => defRole(n).ico || '🏷️';
const coulRole = n => { const c = defRole(n).coul; return /^#[0-9a-f]{6}$/i.test(c || '') ? c : n === 'Backup' ? BK_COUL : ROLE_COUL; };
function rolesDefEcrire(L) { S().rolesDef = L; try { localStorage.setItem(CLE_ROLES, JSON.stringify(L)); } catch (e) {} modifie(); }
const rolesDefPoste = () => { try { const L = JSON.parse(localStorage.getItem(CLE_ROLES) || 'null'); return Array.isArray(L) && L.length ? L : null; } catch (e) { return null; } };
const nomRole = v => String(v || '').replace(/\s+/g, ' ').trim().slice(0, 40);
function roleDefSet(i, k, v) {
  const L = rolesCat().map(x => Object.assign({}, x)), d = L[i]; if (!X.ecriture || !d) return;
  if (k === 'nom') { v = nomRole(v); const old = d.nom; if (i === 0 || v === old) return garderScroll();
    if (!v || L.some((x, q) => q !== i && norm(x.nom) === norm(v))) { msg(v ? 'Ce rôle existe déjà.' : 'Le rôle doit avoir un nom.', false); return garderScroll(); }
    S().roles.forEach(q => { if (q.role === old) q.role = v; }); if (X.roleEdit && X.roleEdit.role === old) X.roleEdit.role = v; if (X.bkRole === old) X.bkRole = v; }
  d[k] = k === 'occ' ? !!v : k === 'ico' ? (String(v).trim() || '🏷️') : String(v).trim().slice(0, k === 'desc' ? 80 : 40); rolesDefEcrire(L); garderScroll();
}
function roleDefDel(i) {
  const L = rolesCat(), d = L[i]; if (!X.ecriture || !d || i === 0) return; const n = (S().roles || []).filter(q => q.role === d.nom).length;
  if (n && !confirm(`Supprimer le rôle « ${d.nom} » ? Il est attribué sur ${n} demi-journée(s) : ces attributions seront retirées.`)) return;
  S().roles = S().roles.filter(q => q.role !== d.nom); if (X.roleEdit && X.roleEdit.role === d.nom) X.roleEdit.role = 'Backup'; if (X.bkRole === d.nom) X.bkRole = 'Backup';
  L.splice(i, 1); rolesDefEcrire(L); garderScroll();
}
// Crée le rôle s'il n'existe pas ; renvoie son nom exact
function roleCreer(v, plus) { v = nomRole(v); if (!v) return ''; const L = rolesCat(), d = L.find(x => norm(x.nom) === norm(v)); if (d) return d.nom; L.push(Object.assign({ nom: v, ico: '🏷️', desc: '', occ: true }, plus)); rolesDefEcrire(L); return v; }
function roleDefAdd() {
  if (!X.ecriture) return; const v = nomRole($('exRdNom').value); if (!v) { msg('Indiquez le nom du rôle.', false); return; }
  if (rolesCat().some(x => norm(x.nom) === norm(v))) { msg('Ce rôle existe déjà.', false); return; }
  const n = roleCreer(v, { ico: $('exRdIco').value.trim() || '🏷️', coul: $('exRdCoul').value }); X.bkRole = n; if (X.roleEdit) X.roleEdit.role = n; garderScroll(); msg(`Rôle « ${n} » ajouté.`);
}
function vRolesDef() {
  if (!X.ecriture) return ''; const L = rolesCat();
  return `<details class="mt-3" style="border:1px solid #ddd6fe;border-radius:12px;padding:10px 14px;background:#faf8ff" ${X.rdOuv ? 'open' : ''}><summary onclick="EXSIM._rdOuv(!this.parentNode.open)" style="cursor:pointer;font-weight:800;color:#6d28d9;font-size:13px">⚙️ Personnaliser les missions et rôles (${L.length})</summary>
    <div style="overflow-x:auto"><table class="ex-tbl mt-2"><thead><tr><th>Icône</th><th>Nom</th><th>Description</th><th>Couleur</th><th>Ne peut pas surveiller<br>en même temps</th><th></th></tr></thead><tbody>${L.map((d, i) => `<tr>
      <td><input type="text" maxlength="8" value="${esc(d.ico || '🏷️')}" style="width:52px;text-align:center" onchange="EXSIM.roleDefSet(${i},'ico',this.value)"></td>
      <td>${i ? `<input type="text" maxlength="40" value="${esc(d.nom)}" style="min-width:170px" onchange="EXSIM.roleDefSet(${i},'nom',this.value)">` : '<b>Backup</b>'}</td>
      <td><input type="text" maxlength="80" value="${esc(d.desc || '')}" style="min-width:220px" onchange="EXSIM.roleDefSet(${i},'desc',this.value)"></td>
      <td><input type="color" value="${coulRole(d.nom)}" style="width:40px;height:28px;padding:0;border:0;background:none;cursor:pointer" onchange="EXSIM.roleDefSet(${i},'coul',this.value)"></td>
      <td style="text-align:center">${i ? `<input type="checkbox" style="width:auto" ${d.occ ? 'checked' : ''} onchange="EXSIM.roleDefSet(${i},'occ',this.checked)">` : '—'}</td>
      <td>${i ? `<button class="ex-b sm" style="color:#b91c1c" title="Supprimer ce rôle" onclick="EXSIM.roleDefDel(${i})">🗑</button>` : ''}</td></tr>`).join('')}</tbody></table></div>
    <div class="flex gap-2 flex-wrap items-center mt-2"><input type="text" id="exRdIco" maxlength="8" value="🎓" style="width:52px;text-align:center" title="Icône"><input type="text" id="exRdNom" maxlength="40" placeholder="Nouvelle mission, ex. Salon de l’étudiant" style="width:280px" onkeydown="if(event.key==='Enter')EXSIM.roleDefAdd()"><input type="color" id="exRdCoul" value="#c2410c" style="width:40px;height:30px;padding:0;border:0;background:none;cursor:pointer" title="Couleur"><button class="ex-b sm vio" onclick="EXSIM.roleDefAdd()">+ Ajouter</button></div></details>`;
}
const rolesAutres = () => (S().roles || []).filter(r => r.jour < S().nbJours);
const rolesDe = (id, jour, demi) => rolesAutres().filter(r => r.id === id && r.jour === jour && r.demi === demi).map(r => r.role);
const aRole = (id, role, j, d) => role === 'Backup' ? backups().some(b => b.id === id && b.jour === j && b.demi === d) : rolesDe(id, j, d).includes(role);
const demiesS = () => [].concat(...Array.from({ length: S().nbJours }, (_, j) => [[j, 0], [j, 1]]));
// Rôles d'une personne : { rôle: [[jour, demi]…] } dans l'ordre de la liste, backup en premier
function rolesPersonne(id) {
  const noms = rolesCat().map(r => r.nom);
  return noms.map(role => ({ role, L: demiesS().filter(([j, d]) => aRole(id, role, j, d)) })).filter(x => x.L.length);
}
const JC = ['Lun', 'Mar', 'Mer', 'Jeu', 'Ven', 'Sam'];
function periodeTxt(L) {
  if (L.length === 2 * S().nbJours) return 'toute la semaine';
  return [...new Set(L.map(x => x[0]))].map(j => { const D = L.filter(x => x[0] === j).map(x => x[1]); return JC[j] + (D.length === 2 ? '' : D[0] ? ' après-midi' : ' matin'); }).join(', ');
}
// Le rôle est-il possible sur cette demi-journée ? backup : personne libre ; autres rôles : personne présente
function etatRole(id, role, j, d, R) {
  if (role === 'Backup') return etatBackup(id, j, d, R);
  const z = zoneDemi(d), v = surv(id), pl = v && v.dispo && v.dispo[String(j)]; if (!(z[1] > z[0])) return { ok: false, txt: 'hors plage horaire' };
  if (pl && !interZ([z], pl.map(p => [h2m(p[0]), h2m(p[1])])).length) return { ok: false, txt: 'indisponible' };
  const sv = R.some(r => r.jour === j && r.surv.includes(id) && demiC({ a0: fenR(r, id)[0] }) === d);
  return sv && defRole(role).occ ? { ok: false, txt: 'surveille déjà' } : { ok: true, txt: sv ? 'surveille aussi' : '' };
}
function rolePoser(id, role, j, d, on, pers) {
  const v = pers || surv(id) || (S().roles || []).find(q => q.id === id); if (!v || aRole(id, role, j, d) === on) return false;
  if (role === 'Backup') { if (on) return bkPose(v, j, d); S().backup = S().backup.filter(b => !(b.id === id && b.jour === j && b.demi === d)); return true; }
  S().roles = (S().roles || []).filter(r => !(r.id === id && r.role === role && r.jour === j && r.demi === d));
  if (on) S().roles.push({ id, nom: v.nom, role, jour: j, demi: d }); return true;
}
function roleEdit(id, role) { X.roleEdit = id && X.ecriture ? { id, role: role || (X.roleEdit && X.roleEdit.id === id ? X.roleEdit.role : 'Backup') } : null; X.dispoEdit = null; garderScroll(); if (id && !role) { const c = $('exRoleCarte'); if (c) c.scrollIntoView({ block: 'nearest' }); } }
function roleCase(j, d) { const E = X.roleEdit; if (!E || !X.ecriture) return; if (rolePoser(E.id, E.role, j, d, !aRole(E.id, E.role, j, d))) modifie(); garderScroll(); }
function roleSemaine(on) {
  const E = X.roleEdit; if (!E || !X.ecriture) return; const R = rowsVue(), non = []; let n = 0;
  demiesS().forEach(([j, d]) => { if (on) { const t = etatRole(E.id, E.role, j, d, R); if (!t.ok) { non.push(libJour(j) + ' ' + DEMI[d].toLowerCase() + ' (' + t.txt + ')'); return; } } if (rolePoser(E.id, E.role, j, d, on)) n++; });
  if (n) modifie(); garderScroll(); if (non.length) msg('Non retenu : ' + non.join(', ') + '.', false);
}
function roleRetirer(id, role) { if (!X.ecriture) return; let n = 0; demiesS().forEach(([j, d]) => { if (rolePoser(id, role, j, d, false)) n++; }); if (n) modifie(); garderScroll(); }
function roleLibre() {
  const n = roleCreer($('exRoleNom').value); if (!n) { msg('Indiquez le nom du rôle.', false); return; } X.roleEdit.role = n; garderScroll();
}
function roleJour(j) { // journée entière : tout cocher, ou tout décocher si c'est déjà fait
  const E = X.roleEdit; if (!E || !X.ecriture) return; const R = rowsVue(), P = [0, 1].filter(d => aRole(E.id, E.role, j, d) || etatRole(E.id, E.role, j, d, R).ok), on = !P.every(d => aRole(E.id, E.role, j, d)); let n = 0;
  P.forEach(d => { if (rolePoser(E.id, E.role, j, d, on)) n++; }); if (n) modifie(); garderScroll();
}
function vRoleEdit() {
  const E = X.roleEdit, v = E && X.ecriture && surv(E.id); if (!v) return '';
  const R = rowsVue(), CAT = rolesCat(), J = Array.from({ length: S().nbJours }, (_, j) => j);
  const tuile = (r, ico, t, i) => `<button type="button" class="ex-opt ${E.role === r ? 'on' : ''}" onclick="EXSIM.roleChoix(${i})"><span class="ico">${ico}</span><span><b>${esc(r)}</b><small>${esc(t)}</small></span></button>`;
  X._roles = CAT.map(r => r.nom);
  return `<div class="ex-card" id="exRoleCarte" style="border-color:#0891b2;border-width:2px"><h3>🏷️ Rôles de <span style="color:#F26522">${esc(v.nom)}</span></h3>
    <div class="ex-q">1. Choisissez le rôle</div>
    <div class="ex-opts">${CAT.map((r, i) => tuile(r.nom, r.ico || '🏷️', r.desc || 'Rôle personnalisé', i)).join('')}</div>
    <div class="flex gap-2 flex-wrap items-center" style="margin-top:8px"><input type="text" id="exRoleNom" maxlength="40" placeholder="Autre rôle…" style="width:220px" onkeydown="if(event.key==='Enter')EXSIM.roleLibre()"><button class="ex-b sm" onclick="EXSIM.roleLibre()">Utiliser ce rôle</button></div>${vRolesDef()}
    <div class="ex-q" style="margin-top:14px">2. Cochez le jour ou la demi-journée du rôle « ${esc(E.role)} » <button class="ex-b sm" onclick="EXSIM.roleSemaine(true)">Toute la semaine</button> <button class="ex-b sm" onclick="EXSIM.roleSemaine(false)">Aucun</button></div>
    <div style="overflow-x:auto"><table class="ex-tbl"><thead><tr><th></th>${J.map(j => `<th style="text-align:center">${esc(libJour(j))}<br><button class="ex-b sm" style="margin-top:4px;text-transform:none;letter-spacing:0" onclick="EXSIM.roleJour(${j})">Journée</button></th>`).join('')}</tr></thead><tbody>${DEMI.map((d, k) => `<tr><td><b>${d}</b></td>${J.map(j => { const on = aRole(E.id, E.role, j, k), t = etatRole(E.id, E.role, j, k, R), non = !t.ok && !on;
      return `<td><div class="ex-dc" style="${non ? 'cursor:not-allowed;background:#f1f5f9;color:#94a3b8' : on ? t.ok ? 'background:#0891b2;color:#fff' : 'background:#fee2e2;color:#b91c1c' : 'background:#fff;color:#64748b;box-shadow:inset 0 0 0 1px #e2e8f0'}" ${non ? '' : `onclick="EXSIM.roleCase(${j},${k})"`}>${on ? '✓ Oui' : non ? '—' : 'Non'}${t.txt ? `<div style="font-size:10.5px;font-weight:600">${esc(t.txt)}</div>` : ''}</div></td>`; }).join('')}</tr>`).join('')}</tbody></table></div>
    <div class="flex gap-2 mt-3 items-center"><button class="ex-b ora" onclick="EXSIM.roleEdit(null)">✓ Terminé</button><span class="text-xs text-gray-400">Une même personne peut avoir plusieurs rôles. Cliquez ensuite sur « Enregistrer » en haut de la page.</span></div></div>`;
}
function celluleRoles(v) {
  return rolesPersonne(v.id).map(x => `<span class="ex-chip" style="margin:0 4px 4px 0;background:${coulRole(x.role)}1a;color:${coulRole(x.role)}">${icoRole(x.role)} ${esc(x.role)} <span style="font-weight:600">· ${esc(periodeTxt(x.L))}</span></span>`).join('')
    + (X.ecriture ? `<button class="ex-b sm" onclick="EXSIM.roleEdit('${esc(v.id)}')">${rolesPersonne(v.id).length ? 'Modifier' : '+ Rôle'}</button>` : '');
}
function vSurv() {
  const s = S(), ro = lecture(), pris = new Set(s.surveillants.map(v => v.id));
  const dispoListe = (X.ref.personnes || []).filter(p => !pris.has(p.id));
  const heuresAff = sid => s.epreuves.reduce((t, e) => t + e.salles.reduce((u, sa) => { if (!sa.surv.includes(sid)) return u; const w = fen(sa, sid, e); return u + Math.max(0, w[1] - w[0]); }, 0), 0);
  let ed = '';
  if (X.dispoEdit && !ro && surv(X.dispoEdit.sid)) {
    const v = surv(X.dispoEdit.sid), j = X.dispoEdit.jour, E = X.dispoEdit, md = E.mode;
    const tuile = (m, ico, t, d) => `<button type="button" class="ex-opt ${md === m ? 'on' : ''}" onclick="EXSIM.dispoMode('${m}')"><span class="ico">${ico}</span><span><b>${t}</b><small>${d}</small></span></button>`;
    const plages = md === 'pres' || md === 'abs' ? `
      <div class="ex-q">2. ${md === 'pres' ? 'Ses heures de <u>présence</u> <span>— il ne pourra surveiller <b>que</b> sur ces créneaux</span>' : 'Ses heures d’<u>absence</u> <span>— il est présent le reste de la journée, mais ne pourra <b>pas</b> surveiller sur ces créneaux</span>'}</div>
      ${E.rows.map((r, i) => `<div class="ex-plage ${md}"><span class="lbl">${md === 'pres' ? '✅ Présent' : '🚫 Absent'}</span> de <input type="time" step="300" value="${esc(r[0])}" oninput="EXSIM.dPlage(${i},0,this.value)"> à <input type="time" step="300" value="${esc(r[1])}" oninput="EXSIM.dPlage(${i},1,this.value)">
        ${E.rows.length > 1 ? `<button type="button" class="ex-b sm red" onclick="EXSIM.dPlageSuppr(${i})" title="Supprimer ce créneau">✕</button>` : ''}</div>`).join('')}
      <button type="button" class="ex-b sm" style="margin-top:6px" onclick="EXSIM.dPlageAjout()">+ Ajouter un créneau ${md === 'pres' ? 'de présence' : 'd’absence'}</button>` : '';
    ed = `<div class="ex-card" style="border-color:#F26522;border-width:2px">
      <h3>🗓️ Disponibilité de <span style="color:#F26522">${esc(v.nom)}</span> — ${esc(libJour(j))}</h3>
      <div class="ex-q">1. Ce jour-là, ce surveillant est…</div>
      <div class="ex-opts">
        ${tuile('plein', '✅', 'Présent toute la journée', 'Peut surveiller à n’importe quelle heure')}
        ${tuile('absent', '⛔', 'Absent toute la journée', 'Ne peut surveiller aucune épreuve ce jour')}
        ${tuile('pres', '🕘', 'Présent seulement sur certaines heures', 'Je saisis ses heures de PRÉSENCE')}
        ${tuile('abs', '🚫', 'Absent sur certaines heures', 'Je saisis ses heures d’ABSENCE')}
      </div>
      ${plages}
      <div id="exDispoRes">${dispoApercu()}</div>
      <div class="flex flex-wrap gap-2 mt-3">
        <button class="ex-b ora" onclick="EXSIM.dispoSauver(false)">✓ Enregistrer pour ${esc(libJour(j))}</button>
        <button class="ex-b" onclick="EXSIM.dispoSauver(true)" title="Même disponibilité pour chaque jour de la simulation">↔ Enregistrer pour toute la semaine</button>
        <span style="flex:1"></span>
        <button class="ex-b" onclick="EXSIM.dispoEdit(null)">Annuler</button></div>
      <p class="text-xs text-gray-400 mt-2">Si une épreuve déjà planifiée devient incompatible, elle apparaît en conflit dans la vue globale.</p></div>`;
  }
  return `${ro ? '' : `<div class="ex-card"><h3>Ajouter des surveillants</h3>
    <div class="ex-add">
      <div class="ex-addc"><div class="ex-addt">Nouveau surveillant</div><p class="ex-aide">Saisissez librement le prénom et le nom (vacataire, intervenant, parent…).</p>
        <div class="ex-row"><input type="text" id="exSPrenom" placeholder="Prénom" onkeydown="if(event.key==='Enter')EXSIM.ajoutLibre()"><input type="text" id="exSNom" placeholder="Nom" onkeydown="if(event.key==='Enter')EXSIM.ajoutLibre()"><button class="ex-b pri" onclick="EXSIM.ajoutLibre()">+ Ajouter</button></div></div>
      <div class="ex-addc"><div class="ex-addt">Depuis le personnel ou les formateurs</div><p class="ex-aide">Recherchez une personne déjà enregistrée dans le CRM.</p>
        <div class="ex-row"><input type="text" list="exPersList" id="exAddSurv" placeholder="Rechercher…" onkeydown="if(event.key==='Enter')EXSIM.ajoutSurv()"><button class="ex-b" onclick="EXSIM.ajoutSurv()">+ Ajouter</button></div>
        <datalist id="exPersList">${dispoListe.map(p => `<option value="${esc(p.nom)}">${esc(p.source)}</option>`).join('')}</datalist></div>
    </div>
    <p class="ex-aide" style="margin:18px 0 0">Tout surveillant ajouté est disponible toute la semaine ; ajustez ensuite ses disponibilités dans le tableau ci-dessous (heures de présence ou heures d’absence).</p></div>`}
    ${ed}${vRoleEdit()}
    <div class="ex-card"><h3>Disponibilités et rôles de la semaine ${ro ? '' : '<span class="normal-case font-semibold text-gray-400">— cliquez sur une case pour la modifier</span>'}</h3>
    ${s.surveillants.length ? `<div style="overflow-x:auto"><table class="ex-tbl"><thead><tr><th>Surveillant</th>${Array.from({ length: s.nbJours }, (_, j) => `<th style="text-align:center">${esc(libJour(j))}</th>`).join('')}<th style="min-width:190px">Rôles</th><th>Affecté</th><th></th></tr></thead><tbody>
      ${s.surveillants.map(v => `<tr><td><b>${esc(v.nom)}</b><div class="text-xs text-gray-400">${esc(v.source || '')}</div></td>
        ${Array.from({ length: s.nbJours }, (_, j) => { const pl = v.dispo[String(j)], cl = !pl ? 'full' : pl.length ? 'part' : 'abs', sel = X.dispoEdit && X.dispoEdit.sid === v.id && X.dispoEdit.jour === j ? 'sel' : '';
          return `<td><div class="ex-dc ${cl} ${sel}" ${ro ? '' : `onclick="EXSIM.dispoEdit('${esc(v.id)}',${j})"`}>${esc(dispoTexte(v, j))}</div></td>`; }).join('')}
        <td>${celluleRoles(v)}</td>
        <td class="text-xs font-bold">${(heuresAff(v.id) / 60).toFixed(1).replace('.', ',')} h</td>
        <td>${ro ? '' : `<button class="ex-b sm red" onclick="EXSIM.retirerSurv('${esc(v.id)}')">Retirer</button>`}</td></tr>`).join('')}
      </tbody></table></div>` : '<p class="text-sm text-gray-400">Aucun surveillant pour l\'instant.</p>'}</div>`;
}
function ajoutSurv() {
  const inp = $('exAddSurv'), nom = String(inp.value || '').trim(); if (!nom) return;
  const p = (X.ref.personnes || []).find(x => norm(x.nom) === norm(nom));
  const id = p ? p.id : 'X-' + norm(nom).replace(/[^A-Z0-9]+/g, '-');
  if (surv(id)) { msg(nom + ' est déjà dans la liste.', false); return; }
  S().surveillants.push({ id, nom: p ? p.nom : nom, source: p ? p.source : 'Externe', dispo: {} });
  S().surveillants.sort((a, b) => nomTri(a.nom).localeCompare(nomTri(b.nom), 'fr'));
  modifie(); rendreTabs(); rendreCorps(); setTimeout(() => $('exAddSurv') && $('exAddSurv').focus(), 0);
}
function ajoutLibre() {
  const pr = String($('exSPrenom').value || '').trim(), no = String($('exSNom').value || '').trim();
  if (!pr || !no) { msg('Indiquez le prénom et le nom du surveillant.', false); return; }
  const prenom = pr.toLowerCase().replace(/(^|[\s-])\S/g, c => c.toUpperCase()), nom = prenom + ' ' + no.toUpperCase();
  const id = 'X-' + norm(nom).replace(/[^A-Z0-9]+/g, '-');
  if (surv(id) || S().surveillants.some(v => norm(v.nom) === norm(nom))) { msg(nom + ' est déjà dans la liste.', false); return; }
  S().surveillants.push({ id, nom, source: 'Ajout libre', dispo: {} });
  S().surveillants.sort((a, b) => nomTri(a.nom).localeCompare(nomTri(b.nom), 'fr'));
  modifie(); rendreTabs(); rendreCorps(); msg(nom + ' ajouté ✓'); setTimeout(() => $('exSPrenom') && $('exSPrenom').focus(), 0);
}
function retirerSurv(id) {
  const n = S().epreuves.filter(e => e.salles.some(sa => sa.surv.includes(id))).length;
  if (n && !confirm(`Ce surveillant est affecté à ${n} épreuve(s). Le retirer de la simulation et de ces épreuves ?`)) return;
  S().epreuves.forEach(e => e.salles.forEach(sa => { sa.surv = sa.surv.filter(x => x !== id); if (sa.cren) delete sa.cren[id]; }));
  S().surveillants = S().surveillants.filter(v => v.id !== id); S().roles = (S().roles || []).filter(r => r.id !== id); if (X.roleEdit && X.roleEdit.id === id) X.roleEdit = null; modifie(); rendreTabs(); rendreCorps();
}
// Éditeur de disponibilité : 4 choix explicites (présent / absent toute la journée, heures de présence, heures d'absence)
function dispoEdit(sid, jour) {
  const v = sid && surv(sid);
  if (!v) { X.dispoEdit = null; rendreCorps(); return; }
  const pl = v.dispo[String(jour)], ab = (v.abs || {})[String(jour)];
  let mode = 'plein', rows = [['', '']];
  if (pl && !pl.length) mode = 'absent';
  else if (ab && ab.length) { mode = 'abs'; rows = ab.map(p => [p[0], p[1]]); }
  else if (pl) { mode = 'pres'; rows = pl.map(p => [p[0], p[1] === '24:00' ? '23:55' : p[1]]); }
  X.roleEdit = null; X.dispoEdit = { sid, jour, mode, rows };
  rendreCorps();
}
function dispoMode(m) {
  const E = X.dispoEdit; if (!E) return;
  if ((m === 'pres' || m === 'abs') && m !== E.mode) {
    const cur = (E.mode === 'pres' || E.mode === 'abs') ? dispoLire(true) : null;   // conversion présence ↔ absence de ce qui est déjà saisi
    if (cur && cur.length) {
      E.rows = absDe(cur).filter(p => !(p[0] === '00:00' && h2m(p[1]) <= h0()) && !(p[1] === '24:00' && h2m(p[0]) >= h1()))
        .map(p => [p[0] === '00:00' ? m2h(h0()) : p[0], p[1] === '24:00' ? m2h(h1()) : p[1]]);
      if (!E.rows.length) E.rows = [['', '']];
    } else E.rows = [m === 'pres' ? [m2h(h0()), m2h(h1())] : ['', '']];
  }
  E.mode = m; rendreCorps();
}
function dPlage(i, k, val) { const E = X.dispoEdit; if (!E || !E.rows[i]) return; E.rows[i][k] = val; const r = $('exDispoRes'); if (r) r.innerHTML = dispoApercu(); }
function dPlageAjout() { X.dispoEdit.rows.push(['', '']); rendreCorps(); }
function dPlageSuppr(i) { X.dispoEdit.rows.splice(i, 1); rendreCorps(); }
// Créneaux saisis, triés et fusionnés ; null si incomplet (message sauf silencieux)
function dispoLire(silencieux) {
  const E = X.dispoEdit, pl = [];
  for (const r of E.rows) {
    if (!r[0] && !r[1]) continue;
    const a = h2m(r[0]), b = h2m(r[1]);
    if (isNaN(a) || isNaN(b)) { if (!silencieux) msg('Créneau incomplet : indiquez l’heure de début et l’heure de fin.', false); return null; }
    if (b <= a) { if (!silencieux) msg('Créneau incohérent : ' + r[0] + ' → ' + r[1] + ' (la fin doit être après le début).', false); return null; }
    pl.push([r[0], r[1]]);
  }
  pl.sort((x, y) => h2m(x[0]) - h2m(y[0]));
  const fus = [];
  pl.forEach(p => { const d = fus[fus.length - 1]; if (d && h2m(p[0]) <= h2m(d[1])) { if (h2m(p[1]) > h2m(d[1])) d[1] = p[1]; } else fus.push([p[0], p[1]]); });
  return fus;
}
// Aperçu lisible + frise de la journée
function dispoApercu() {
  const E = X.dispoEdit; if (!E) return '';
  let pres, txt;
  if (E.mode === 'plein') { pres = [['00:00', '24:00']]; txt = 'Peut surveiller <b>toute la journée</b>.'; }
  else if (E.mode === 'absent') { pres = []; txt = 'Ne peut surveiller <b>aucune épreuve</b> ce jour.'; }
  else {
    const pl = dispoLire(true);
    if (!pl) return `<div class="ex-res warn">⚠️ Complétez les heures (début et fin de chaque créneau).</div>`;
    if (!pl.length) return `<div class="ex-res warn">⚠️ Saisissez au moins un créneau ${E.mode === 'pres' ? 'de présence' : 'd’absence'}.</div>`;
    pres = E.mode === 'pres' ? pl : absDe(pl);
    const lib = L => L.map(p => p[0] + '–' + p[1]).join(', ');
    txt = E.mode === 'pres' ? 'Peut surveiller <b>uniquement</b> : ' + lib(pl) + '.' : 'Peut surveiller toute la journée <b>sauf</b> : ' + lib(pl) + '.';
  }
  const D0 = h0(), D1 = h1(), span = Math.max(1, D1 - D0), pc = m => ((Math.min(D1, Math.max(D0, m)) - D0) / span * 100);
  const segs = pres.map(p => [h2m(p[0]), h2m(p[1])]).filter(z => z[1] > D0 && z[0] < D1)
    .map(z => `<div style="position:absolute;top:0;bottom:0;left:${pc(z[0]).toFixed(2)}%;width:${(pc(z[1]) - pc(z[0])).toFixed(2)}%;background:#10b981"></div>`).join('');
  return `<div class="ex-res">➜ <b>Résultat :</b> ${txt}
    <div style="position:relative;height:14px;border-radius:7px;background:repeating-linear-gradient(45deg,#e2e8f0 0 6px,#f1f5f9 6px 12px);overflow:hidden;margin-top:8px">${segs}</div>
    <div class="flex justify-between text-[10px] text-gray-400 font-bold mt-1"><span>${m2h(D0)}</span><span>🟩 disponible · ▨ non disponible</span><span>${m2h(D1)}</span></div></div>`;
}
function dispoSauver(semaine) {
  const E = X.dispoEdit, v = E && surv(E.sid); if (!v) return;
  v.abs = v.abs || {};
  let pres = null, abs = null;
  if (E.mode === 'absent') pres = [];
  else if (E.mode === 'pres' || E.mode === 'abs') {
    const pl = dispoLire(false); if (!pl) return;
    if (!pl.length) { msg('Saisissez au moins un créneau ' + (E.mode === 'pres' ? 'de présence' : 'd’absence') + ', ou choisissez « toute la journée ».', false); return; }
    if (E.mode === 'pres') pres = pl; else { abs = pl; pres = absDe(pl); }
  }
  const jours = semaine ? Array.from({ length: S().nbJours }, (_, k) => String(k)) : [String(E.jour)];
  jours.forEach(k => {
    if (pres === null) delete v.dispo[k]; else v.dispo[k] = JSON.parse(JSON.stringify(pres));
    if (abs) v.abs[k] = JSON.parse(JSON.stringify(abs)); else delete v.abs[k];
  });
  // créneaux où ce surveillant est déjà positionné mais n'est plus disponible → erreur immédiate
  const KO = [];
  S().epreuves.forEach(e => e.salles.forEach(sa => { if (sa.surv.includes(v.id) && etatSurv(v.id, e, sa.id).indispo) KO.push(`${libJour(e.jour)} ${e.debut}–${e.fin} · ${e.classe} ${e.matiere || ''} (salle ${salle(sa.id).num})`); }));
  ((S().optim || {}).groupes || []).forEach(g => { if ((g.surv || []).includes(v.id) && !dispoOk(v, g.jour, ...fenG(g, v.id))) KO.push(`${libJour(g.jour)} ${m2h(g.a0)}–${m2h(g.a1)} · salle ${salle(g.salleId).num} (optimisation)`); });
  X.dispoEdit = null; modifie(); rendreCorps();
  if (KO.length) msg(`⛔ ${v.nom} n’est plus disponible sur ${KO.length} créneau(x) où il est positionné : ${KO.join(' ; ')}. Remplacez-le (créneaux marqués d’un ! rouge dans la vue globale).`, false);
  else msg(v.nom + ' : disponibilité enregistrée ' + (semaine ? 'pour toute la semaine' : 'pour ' + libJour(E.jour)) + ' ✓ — pensez à 💾 Enregistrer la simulation');
}
// Complément de plages sur la journée entière (00:00–24:00) : présence ↔ absence
function absDe(pl) {
  const out = []; let t = 0;
  pl.slice().sort((a, b) => h2m(a[0]) - h2m(b[0])).forEach(p => { const a = h2m(p[0]), b = h2m(p[1]); if (a > t) out.push([m2h(t), m2h(a)]); t = Math.max(t, b); });
  if (t < 1440) out.push([m2h(t), '24:00']);
  return out;
}

/* ---------- 3. Classes ---------- */
function vClasses() {
  const s = S(), ro = lecture() ? 'disabled' : '', sel = new Set(s.classes.map(c => c.classe));
  const q = norm(X.filtreClasse || '');
  const L = (X.ref.classes || []).filter(c => !q || norm(c.classe).includes(q));
  return (s.classes.length ? vTT() + vAbs() : '') + `<div class="ex-card"><h3>Classes concernées par la simulation</h3>
    <div class="flex gap-2 flex-wrap items-center mb-3"><input type="text" style="max-width:280px" placeholder="Filtrer…" value="${esc(X.filtreClasse || '')}" oninput="EXSIM.filtreClasse(this.value)" id="exFC">
      ${ro ? '' : `<button class="ex-b sm" onclick="EXSIM.toutesClasses(true)">Tout cocher (filtre)</button><button class="ex-b sm" onclick="EXSIM.toutesClasses(false)">Tout décocher (filtre)</button>`}
      <span class="text-xs text-gray-400">Effectifs : étudiants actifs du CRM (hors sortis et prospects).</span></div>
    <div class="ex-grid">${L.map(c => `<label class="ex-srow ${sel.has(c.classe) ? '' : 'off'}" style="display:flex;gap:8px;align-items:center;cursor:pointer;opacity:1">
      <input type="checkbox" ${ro} ${sel.has(c.classe) ? 'checked' : ''} onchange="EXSIM.classe('${esc(c.classe)}',this.checked)" style="width:auto">
      ${sel.has(c.classe) ? `<span class="ex-dot" style="background:${couleur(c.classe)}"></span>` : ''}
      <span><b>${esc(c.classe)}</b><br><span class="text-xs text-gray-500">${c.effectif} étudiant(s)${(X.ref.matieresExb[c.classe] || []).length ? ' · ' + X.ref.matieresExb[c.classe].length + ' matière(s) EXB' : ''}</span></span></label>`).join('')}</div></div>`;
}
function vTT() {
  const s = S(); if (!s.classes.length) return '';
  const q = norm(X.ttFiltre || ''), tous = [].concat(...s.classes.map(c => etudiants(c.classe).map(e => ({ id: e.id, nom: e.nom, classe: c.classe })))).sort((a, b) => nomTri(a.nom).localeCompare(nomTri(b.nom), 'fr'));
  const sel = tous.filter(estTT), L = tous.filter(e => !q || norm(e.nom + ' ' + e.classe).includes(q));
  const arg = e => `'${esc(e.id || '')}','${esc(e.classe)}','${esc(e.nom).replace(/&#39;/g, '')}'`;
  return `<div class="ex-card" id="exTT" style="border-color:#eab308"><h3>⏱ Étudiants en tiers temps (TT) <span class="normal-case font-semibold text-gray-400">— ${sel.length} sélectionné(s)</span></h3>
    <p class="text-xs text-gray-500 mb-2">Sélectionnez une seule fois les étudiants en tiers temps : tout le reste (plans de classe, horaires, alertes de surveillance, feuilles d'émargement) se met à jour automatiquement. TT = 1/3 de la durée en plus, <b>après</b> l'épreuve le matin, <b>avant</b> l'épreuve l'après-midi.</p>
    <div style="display:flex;flex-wrap:wrap;gap:5px;margin-bottom:8px">${sel.length ? sel.map(e => `<span class="ex-chip" style="background:#fde047;border-color:#ca8a04;color:#713f12;font-weight:800">TT · ${esc(nomTri(e.nom))} <span style="font-weight:500">(${esc(e.classe)})</span>${X.ecriture ? `<button onclick="EXSIM.ttBascule(${arg(e)})" title="Retirer le tiers temps">×</button>` : ''}</span>`).join('') : '<span class="text-xs text-gray-400">Aucun étudiant en tiers temps pour l’instant.</span>'}</div>
    <div class="flex gap-2 items-center flex-wrap"><input type="text" id="exTTf" style="max-width:320px" placeholder="🔎 Rechercher un étudiant ou une classe…" value="${esc(X.ttFiltre || '')}" oninput="EXSIM.ttFiltre(this.value)">
      <span class="text-xs text-gray-400">${L.length} étudiant(s) — cochez pour ajouter</span></div>
    <div style="max-height:300px;overflow:auto;margin-top:6px;display:grid;grid-template-columns:repeat(auto-fill,minmax(260px,1fr));gap:2px 12px">
      ${L.map(e => `<label style="display:flex;gap:6px;align-items:center;font-size:12.5px;padding:3px 6px;border-radius:6px;${estTT(e) ? 'background:#fef9c3;font-weight:800' : ''}"><input type="checkbox" style="width:auto" ${X.ecriture ? '' : 'disabled'} ${estTT(e) ? 'checked' : ''} onchange="EXSIM.ttBascule(${arg(e)})"><span class="ex-dot" style="background:${couleur(e.classe)}"></span>${esc(nomTri(e.nom))} <span class="text-gray-400">· ${esc(e.classe)}</span></label>`).join('')}</div></div>`;
}
function vAbs() {
  const s = S(); if (!s.classes.length) return '';
  const q = norm(X.absFiltre || ''), tous = [].concat(...s.classes.map(c => etudiants(c.classe).map(e => ({ id: e.id, nom: e.nom, classe: c.classe })))).sort((a, b) => nomTri(a.nom).localeCompare(nomTri(b.nom), 'fr'));
  const sel = tous.filter(estAbsent), L = q ? tous.filter(e => norm(e.nom + ' ' + e.classe).includes(q)) : [];
  const arg = e => `'${esc(e.id || '')}','${esc(e.classe)}','${esc(e.nom).replace(/&#39;/g, '')}'`;
  return `<div class="ex-card" id="exAbs" style="border-color:#dc2626"><h3>🚫 Étudiants qui ne viendront pas <span class="normal-case font-semibold text-gray-400">— ${sel.length} retiré(s)</span></h3>
    <p class="text-xs text-gray-500 mb-2">Uniquement si vous êtes certain de leur absence : ils sont retirés des plans de classe, de l'optimisation (places libérées) et des feuilles d'émargement. Ils restent listés dans « Étudiants non représentés ».</p>
    <div style="display:flex;flex-wrap:wrap;gap:5px;margin-bottom:8px">${sel.length ? sel.map(e => `<span class="ex-chip" style="background:#fee2e2;border-color:#dc2626;color:#7f1d1d;font-weight:800">🚫 ${esc(nomTri(e.nom))} <span style="font-weight:500">(${esc(e.classe)})</span>${X.ecriture ? `<button onclick="EXSIM.absBascule(${arg(e)})" title="Rétablir">↺</button>` : ''}</span>`).join('') : '<span class="text-xs text-gray-400">Aucun étudiant retiré.</span>'}</div>
    <input type="text" id="exAbsF" style="max-width:320px" placeholder="🔎 Rechercher l'étudiant à retirer…" value="${esc(X.absFiltre || '')}" oninput="EXSIM.absFiltre(this.value)">
    ${L.length ? `<div style="max-height:220px;overflow:auto;margin-top:6px;display:grid;grid-template-columns:repeat(auto-fill,minmax(260px,1fr));gap:2px 12px">${L.map(e => `<label style="display:flex;gap:6px;align-items:center;font-size:12.5px;padding:3px 6px;border-radius:6px;${estAbsent(e) ? 'background:#fee2e2;font-weight:800' : ''}"><input type="checkbox" style="width:auto" ${X.ecriture ? '' : 'disabled'} ${estAbsent(e) ? 'checked' : ''} onchange="EXSIM.absBascule(${arg(e)})"><span class="ex-dot" style="background:${couleur(e.classe)}"></span>${esc(nomTri(e.nom))} <span class="text-gray-400">· ${esc(e.classe)}</span></label>`).join('')}</div>` : ''}</div>`;
}
// clic sur un étudiant (plans, émargements) : petit menu absent / tiers temps
function etuMenu(ev, id, classe, nom) {
  ev.stopPropagation(); ev.preventDefault(); if (!X.ecriture) return;
  const old = $('exEtuMenu'); if (old) old.remove();
  const p = { id, classe, nom }, k = id || (classe + '|' + nom), abs = !!(S().absents && S().absents[k]), tt = estTT(p);
  const m = document.createElement('div'); m.id = 'exEtuMenu';
  m.style.cssText = `position:fixed;z-index:100000;left:${Math.min(ev.clientX, innerWidth - 270)}px;top:${Math.min(ev.clientY + 6, innerHeight - 170)}px;width:260px;background:#fff;border:1.5px solid #1A4E8A;border-radius:10px;box-shadow:0 10px 30px rgba(0,0,0,.25);padding:10px;font-size:13px`;
  const a = `'${esc(id)}','${esc(classe)}','${esc(nom)}'`;
  m.innerHTML = `<div style="font-weight:900;color:#1A4E8A">${esc(nomTri(nom))}</div><div style="color:#64748b;font-size:11.5px;margin-bottom:8px">${esc(classe)}${tt ? ' · TT' : ''}${abs ? ' · noté absent' : ''}</div>
    <button class="ex-b sm" style="width:100%;margin-bottom:5px;${abs ? '' : 'background:#fee2e2;border-color:#dc2626;color:#7f1d1d'}" onclick="document.getElementById('exEtuMenu').remove();EXSIM.absBascule(${a})">${abs ? '↺ Rétablir (présent)' : '🚫 Noter absent — retirer des plans et émargements'}</button>
    <button class="ex-b sm" style="width:100%;margin-bottom:5px;background:#fef9c3;border-color:#eab308;color:#713f12" onclick="document.getElementById('exEtuMenu').remove();EXSIM.ttBascule(${a})">${tt ? '⏱ Retirer le tiers temps' : '⏱ Donner un tiers temps'}</button>
    <button class="ex-b sm" style="width:100%" onclick="document.getElementById('exEtuMenu').remove()">Fermer</button>`;
  document.body.appendChild(m);
  setTimeout(() => document.addEventListener('click', function f(e) { const x = $('exEtuMenu'); if (x && !x.contains(e.target)) x.remove(); document.removeEventListener('click', f); }), 0);
}
function absFiltre(v) { X.absFiltre = v; garderScroll(); const i = $('exAbsF'); if (i) { i.focus(); i.setSelectionRange(v.length, v.length); } }
// retire (ou rétablit) un étudiant : purge immédiate de la proposition / optimisation, place libérée
function absBascule(id, classe, nom, sansRendu) {
  if (!X.ecriture) return;
  const s = S(), k = id || (classe + '|' + (etudiants(classe).find(e => e.nom.replace(/'/g, '') === nom) || { nom }).nom);
  s.absents = s.absents || {};
  if (vueEDT() && !s.absents[k]) edtFiger(...grpSrc());   // sa place se libère, les autres gardent la leur
  if (s.absents[k]) { delete s.absents[k]; msg(`${nomCourt(nom)} rétabli — relancez le calcul pour lui redonner une place.`); }
  else { s.absents[k] = true;
    [s.optim, X.prop, X.propAlt].forEach(R => { if (!R) return;
      R.groupes.forEach(g => { const sortants = (g.places || []).concat(g.restants || []).filter(p => cleE(p, p) === k);
        if (!sortants.length) return;
        g.places = (g.places || []).filter(p => cleE(p, p) !== k); g.restants = (g.restants || []).filter(p => cleE(p, p) !== k);
        sortants.forEach(p => { const pa = g.parts.find(q => q.epId === p.epId); if (pa) pa.n = Math.max(0, pa.n - 1); });
        g.parts = g.parts.filter(p => p.n > 0); g.pic = nbEtus(g); g.nonPlaces = new Set(g.restants.map(p => cleE(p, p))).size; });
      const vides = R.groupes.filter(g => !g.parts.length); vides.forEach(g => R.groupes.splice(R.groupes.indexOf(g), 1)); R.apres.salles = R.groupes.length; });
    msg(`${nomCourt(nom)} retiré : il ne figure plus sur les plans ni les émargements.`); }
  modifie(); if (s.optim || s.statut === 'terminee') { clearTimeout(X._svPlan); X._svPlan = setTimeout(() => enregistrer(), 1500); }
  if (!sansRendu) garderScroll();
}
// Étudiants non représentés : retirés (absents), sans place, ou absents de tout plan pour un de leurs écrits
function nonRepresentes(R, GG) {
  const s = S(), out = { absents: [], sansPlace: [], hors: [], absJour: [] };
  const EPa = vueEDT() ? edtPl().abs : {}, dmE = e => e.jour + '|' + (h2m(e.debut) < MIDI ? 'matin' : 'aprem') + '|';
  s.classes.forEach(c => etudiants(c.classe).forEach(e => { const x = Object.assign({ classe: c.classe }, e); if (estAbsent(x)) out.absents.push(x); }));
  const vu = {}, places = {};
  GG.forEach(g => { (g.places || []).forEach(p => { (places[p.epId] = places[p.epId] || new Set()).add(cleE(p, p)); });
    (g.restants || []).forEach(p => { const k = cleE(p, p); if (!vu[k]) { vu[k] = 1; out.sansPlace.push(Object.assign({ ou: 'salle ' + salle(g.salleId).num + ' · ' + (g.merged ? libDemi(g.demi) : libJour(g.jour)) }, p)); } }); });
  const eps = s.epreuves.filter(e => !estOral(e) && (!R || !R.epIds || R.epIds.includes(e.id)));
  const dejaH = new Set(out.sansPlace.map(p => cleE(p, p)));
  eps.forEach(e => presents(e.classe).forEach(x => { const p = Object.assign({ classe: e.classe }, x), k = cleE(p, p);
    if (EPa[dmE(e) + k]) { if (!out.absJour.some(a => a.cle === dmE(e) + k)) out.absJour.push(Object.assign({ cle: dmE(e) + k, ou: libJour(e.jour) + ' ' + (h2m(e.debut) < MIDI ? 'matin' : 'après-midi') }, p)); return; }
    if (!(places[e.id] && places[e.id].has(k)) && !dejaH.has(k)) { dejaH.add(k); out.hors.push(Object.assign({ ou: (e.matiere || 'épreuve') + ' · ' + libJour(e.jour) + ' ' + e.debut }, p)); } }));
  return out;
}
function vNonRep(R, GG) {
  const N = nonRepresentes(R, GG), tot = N.absents.length + N.sansPlace.length + N.hors.length + N.absJour.length;
  const arg = e => `'${esc(e.id || '')}','${esc(e.classe)}','${esc(e.nom).replace(/&#39;/g, '')}'`;
  const ligne = (e, motif, coul, act) => `<tr><td><b>${esc(nomTri(e.nom))}</b></td><td><span class="ex-dot" style="display:inline-block;background:${couleur(e.classe)}"></span> ${esc(e.classe)}</td><td><span style="color:${coul};font-weight:700">${motif}</span></td><td class="text-xs text-gray-500">${esc(e.ou || '')}</td><td>${act}</td></tr>`;
  return `<details class="ex-card" ${tot && !X.nrFerme ? 'open' : ''} ontoggle="EXSIM._nr(!this.open)" style="border-color:${tot ? '#dc2626' : '#10b981'}"><summary class="cursor-pointer" style="font-weight:900;color:${tot ? '#b91c1c' : '#047857'}">${tot ? `⚠ Étudiants non représentés sur les plans : ${tot}` : '✓ Tous les étudiants sont représentés sur les plans'} <span class="text-xs text-gray-500" style="font-weight:600">— ${N.absents.length} retiré(s)${N.absJour.length ? ` · ${N.absJour.length} absent(s) sur une demi-journée` : ''} · ${N.sansPlace.length} sans place · ${N.hors.length} hors plan</span></summary>
    ${tot ? `<table class="ex-tbl mt-2"><thead><tr><th>Étudiant</th><th>Classe</th><th>Motif</th><th>Détail</th><th></th></tr></thead><tbody>
      ${N.absents.map(e => ligne(e, '🚫 Retiré (ne vient pas)', '#7f1d1d', X.ecriture ? `<button class="ex-b sm" onclick="EXSIM.absBascule(${arg(e)})">↺ Rétablir</button>` : '')).join('')}
      ${N.absJour.map(e => ligne(e, '🚫 Absent cette demi-journée', '#7f1d1d', X.ecriture ? `<button class="ex-b sm" onclick="EXSIM.edtAbsRet('${esc(e.cle).replace(/&#39;/g, "\\'")}')">↺ Rétablir</button>` : '')).join('')}
      ${N.sansPlace.map(e => ligne(e, '🪑 Sans place', '#b45309', X.ecriture ? `<button class="ex-b sm" onclick="EXSIM.absBascule(${arg(e)})">🚫 Ne vient pas</button>` : '')).join('')}
      ${N.hors.map(e => ligne(e, '❔ Hors plan', '#b91c1c', X.ecriture ? `<button class="ex-b sm" onclick="EXSIM.absBascule(${arg(e)})">🚫 Ne vient pas</button>` : '')).join('')}</tbody></table>
      <p class="text-xs text-gray-500 mt-1">« Sans place » : la salle manque de places. « Hors plan » : écrit dont la classe est figée ou absente de la proposition, ou étudiant ajouté depuis le calcul (relancez-le).</p>` : ''}
    ${X.ecriture ? `<div class="mt-2"><button class="ex-b sm" onclick="EXSIM.onglet('classes');setTimeout(()=>{const e=document.getElementById('exAbs');if(e)e.scrollIntoView({behavior:'smooth'})},60)">🚫 Gérer les étudiants qui ne viendront pas</button></div>` : ''}</details>`;
}
function ttFiltre(v) { X.ttFiltre = v; garderScroll(); const i = $('exTTf'); if (i) { i.focus(); i.setSelectionRange(v.length, v.length); } }
function ttBascule(id, classe, nom) {
  if (!X.ecriture) return;
  const s = S(), k = id || (classe + '|' + (etudiants(classe).find(e => e.nom.replace(/'/g, '') === nom) || { nom }).nom);
  s.tt = s.tt || {}; if (s.tt[k]) delete s.tt[k]; else s.tt[k] = true;
  modifie(); if (s.optim || s.statut === 'terminee') { clearTimeout(X._svPlan); X._svPlan = setTimeout(() => enregistrer(), 1500); }
  garderScroll();
}
function filtreClasse(v) { X.filtreClasse = v; rendreCorps(); const i = $('exFC'); if (i) { i.focus(); i.setSelectionRange(v.length, v.length); } }
function classe(c, on) {
  const s = S();
  if (on) { if (!s.classes.some(x => x.classe === c)) s.classes.push({ classe: c, effectif: effectifRef(c) }); }
  else {
    const n = s.epreuves.filter(e => e.classe === c).length;
    if (n && !confirm(`${c} a ${n} épreuve(s) planifiée(s). Les supprimer ?`)) { rendreCorps(); return; }
    s.epreuves = s.epreuves.filter(e => e.classe !== c); s.classes = s.classes.filter(x => x.classe !== c);
  }
  if (!X.classeSel || !s.classes.some(x => x.classe === X.classeSel)) X.classeSel = (s.classes[0] || {}).classe || null;
  modifie(); rendreTabs(); rendreCorps();
}
const effectifRef = c => ((X.ref.classes || []).find(x => x.classe === c) || {}).effectif || 0;
function toutesClasses(on) {
  const q = norm(X.filtreClasse || '');
  const L = (X.ref.classes || []).filter(c => !q || norm(c.classe).includes(q));
  if (!on && S().epreuves.some(e => L.some(c => c.classe === e.classe)) && !confirm('Des épreuves planifiées seront supprimées. Continuer ?')) return;
  L.forEach(c => { if (on) { if (!S().classes.some(x => x.classe === c.classe)) S().classes.push({ classe: c.classe, effectif: c.effectif }); } else { S().epreuves = S().epreuves.filter(e => e.classe !== c.classe); S().classes = S().classes.filter(x => x.classe !== c.classe); } });
  X.classeSel = (S().classes[0] || {}).classe || null; modifie(); rendreTabs(); rendreCorps();
}

/* ---------- 4. Salles ---------- */
function vSalles() {
  const s = S(), ro = lecture() ? 'disabled' : '', sel = new Set(s.salles.map(x => x.id));
  const parCampus = {}; (X.ref.salles || []).forEach(x => (parCampus[x.campus || '—'] = parCampus[x.campus || '—'] || []).push(x));
  return Object.keys(parCampus).sort().map(cp => `<div class="ex-card"><h3>${esc(cp)} ${ro ? '' : `<button class="ex-b sm" style="margin-left:8px" onclick="EXSIM.campus('${esc(cp)}',true)">Tout cocher</button> <button class="ex-b sm" onclick="EXSIM.campus('${esc(cp)}',false)">Tout décocher</button>`}</h3>
    <div class="ex-grid">${parCampus[cp].map(x => { const p = plan(x.id), np = p ? p.bureaux.filter(b => b.type !== 'prof').reduce((t, b) => t + (b.places || []).length, 0) : 0;
      return `<label class="ex-srow ${sel.has(x.id) ? '' : 'off'}" style="display:flex;gap:8px;align-items:center;cursor:pointer;opacity:1">
      <input type="checkbox" ${ro} ${sel.has(x.id) ? 'checked' : ''} onchange="EXSIM.salle('${esc(x.id)}',this.checked)" style="width:auto">
      <span><b>Salle ${esc(x.num)}</b><br><span class="text-xs text-gray-500">${sel.has(x.id) ? esc(resumeDispo(x.id)) : (x.capacite || '?') + ' places' + (p ? ` · 🪑 plan : ${np} places` : '')}</span>${sel.has(x.id) ? '<br>' + dispoBtn(x.id) : ''}</span></label>`; }).join('')}</div>
      ${X.dispoOuv && sel.has(X.dispoOuv) && parCampus[cp].some(x => x.id === X.dispoOuv) ? vDispo(X.dispoOuv) + `<div style="overflow:auto">${planHtml({ salleId: X.dispoOuv, parts: [], places: [], pic: 0 })}</div>` : ''}</div>`).join('')
    + '<p class="text-xs text-gray-400">Par défaut chaque salle est disposée en 2 rangées de bureaux de 2 (selon sa capacité). Le bouton 📐 Disposition permet de passer en 2 rangées de 3 ou en mixte, rangée par rangée ; un plan de salle enregistré peut aussi être repris tel quel.</p>';
}
function salleCoche(id, on) {
  const s = S();
  if (on) { const x = (X.ref.salles || []).find(y => y.id === id); if (x && !s.salles.some(y => y.id === id)) s.salles.push(Object.assign({}, x)); }
  else {
    const n = s.epreuves.filter(e => e.salles.some(sa => sa.id === id)).length;
    if (n && !confirm(`Cette salle est utilisée par ${n} épreuve(s). La retirer de ces épreuves ?`)) { rendreCorps(); return; }
    s.epreuves.forEach(e => { e.salles = e.salles.filter(sa => sa.id !== id); }); s.salles = s.salles.filter(y => y.id !== id);
  }
  s.salles.sort((a, b) => (a.campus + a.num).localeCompare(b.campus + b.num, 'fr', { numeric: true }));
  modifie(); rendreTabs(); rendreCorps();
}
function campus(cp, on) {
  const L = (X.ref.salles || []).filter(x => (x.campus || '—') === cp);
  if (!on && S().epreuves.some(e => e.salles.some(sa => L.some(x => x.id === sa.id))) && !confirm('Des épreuves utilisent ces salles ; elles en seront retirées. Continuer ?')) return;
  L.forEach(x => { if (on) { if (!S().salles.some(y => y.id === x.id)) S().salles.push(Object.assign({}, x)); } else { S().epreuves.forEach(e => { e.salles = e.salles.filter(sa => sa.id !== x.id); }); S().salles = S().salles.filter(y => y.id !== x.id); } });
  S().salles.sort((a, b) => (a.campus + a.num).localeCompare(b.campus + b.num, 'fr', { numeric: true }));
  modifie(); rendreTabs(); rendreCorps();
}

/* ---------- 5. EDT par classe ---------- */
function vEdt() {
  const s = S();
  if (!s.classes.length) return '<div class="ex-card">Cochez d\'abord les classes (onglet 🎓 Classes).</div>';
  if (!s.salles.length || !s.surveillants.length) return `<div class="ex-card">Il manque ${!s.salles.length ? 'les salles (onglet 🏫 Salles)' : ''}${!s.salles.length && !s.surveillants.length ? ' et ' : ''}${!s.surveillants.length ? 'les surveillants (onglet 👁 Surveillants)' : ''} avant de construire les emplois du temps.</div>`;
  if (!s.classes.some(c => c.classe === X.classeSel)) X.classeSel = s.classes[0].classe;
  const an = analyse(), c = X.classeSel, H = (h1() - h0()) * PPM, ro = lecture();
  const cls = s.classes.map(k => {
    const E = s.epreuves.filter(e => e.classe === k.classe), hh = E.reduce((t, e) => t + h2m(e.fin) - h2m(e.debut), 0);
    const pb = E.reduce((t, e) => t + ((an.parEp[e.id] || {}).c || 0), 0), at = E.reduce((t, e) => t + ((an.parEp[e.id] || {}).a || 0), 0);
    return `<div class="it ${k.classe === c ? 'on' : ''}" onclick="EXSIM.choixClasse('${esc(k.classe)}')"><span class="ex-dot" style="background:${couleur(k.classe)}"></span>
      <span style="flex:1;min-width:0"><span style="display:block;overflow:hidden;text-overflow:ellipsis;white-space:nowrap">${esc(k.classe)}</span><span class="text-xs text-gray-400 font-semibold">${E.length} épreuve(s) · ${(hh / 60).toFixed(1).replace('.', ',')} h · ${effectif(k.classe)} étu.</span></span>
      ${pb ? '<span title="conflit">⛔</span>' : at ? '<span title="point d\'attention">⚠</span>' : E.length ? '<span>✓</span>' : ''}</div>`;
  }).join('');
  const heures = []; for (let m = Math.ceil(h0() / 60) * 60; m <= h1(); m += 60) heures.push(m);
  const cols = Array.from({ length: s.nbJours }, (_, j) => {
    const EJ = s.epreuves.filter(e => e.classe === c && e.jour === j).sort((a, b) => h2m(a.debut) - h2m(b.debut) || h2m(b.fin) - h2m(a.fin));
    const voie = {}, nbV = {}; // répartition en colonnes des épreuves qui se chevauchent
    { let grp = [], finG = -1, fins = []; const clore = () => { const n = fins.length || 1; grp.forEach(id => nbV[id] = n); grp = []; fins = []; };
      EJ.forEach(e => { const a0 = h2m(e.debut), a1 = h2m(e.fin); if (grp.length && a0 >= finG) clore();
        let v = fins.findIndex(f => f <= a0); if (v < 0) { v = fins.length; fins.push(a1); } else fins[v] = a1;
        voie[e.id] = v; grp.push(e.id); finG = Math.max(grp.length > 1 ? finG : -1, a1); });
      clore(); }
    const blocs = EJ.map(e => {
      const p = an.parEp[e.id] || {}, col = couleur(c), top = (h2m(e.debut) - h0()) * PPM, h = (h2m(e.fin) - h2m(e.debut)) * PPM;
      const nv = nbV[e.id] || 1, lr = nv > 1 ? `left:calc(${voie[e.id] * 100 / nv}% + 2px);right:auto;width:calc(${100 / nv}% - 4px);` : '';
      return `<div class="ex-blk ${p.c ? 'err' : p.a ? 'warn' : ''} ${X.draft && X.draft.id === e.id ? 'sel' : ''}" style="${lr}top:${top}px;height:${Math.max(h, 18)}px;background:${col}1a;border-left-color:${col}" ${ro ? `onclick="event.stopPropagation();EXSIM.editer('${e.id}')"` : `onpointerdown="EXSIM.glisser(event,'${e.id}')" onclick="event.stopPropagation()"`} title="${esc(e.matiere)} ${e.debut}–${e.fin}">
        ${ro ? '' : `<button class="ex-dupb" title="Dupliquer cette épreuve" onpointerdown="event.stopPropagation()" onclick="event.stopPropagation();EXSIM.dupRapide('${e.id}')">⧉</button>`}${estOral(e) ? '<span style="background:#fef3c7;color:#92400e;border-radius:4px;padding:0 4px;font-size:10px;font-weight:800;margin-right:3px">🗣 ORAL</span>' : ''}<b>${esc(e.matiere || 'Épreuve')}</b>${e.debut}–${e.fin}<br>${e.salles.map(sa => '🏫 ' + esc(salle(sa.id).num) + (sa.n != null && sa.n !== '' ? ' (' + sa.n + ' étu.)' : '') + (sa.surv.length ? ' · ' + sa.surv.map(x => esc((surv(x) || { nom: '?' }).nom)).join(', ') : ' · <span style="color:#b45309">sans surveillant</span>')).join('<br>') || '<span style="color:#b45309">aucune salle</span>'}</div>`;
    }).join('');
    const sv = X.draft && s.epreuves.find(e => e.id === X.draft.id);
    const ghost = X.draft && X.draft.classe === c && X.draft.jour === j && (!sv || sv.jour !== X.draft.jour || sv.debut !== X.draft.debut || sv.fin !== X.draft.fin)
      ? `<div class="ex-blk ghost sel" style="top:${(h2m(X.draft.debut) - h0()) * PPM}px;height:${Math.max((h2m(X.draft.fin) - h2m(X.draft.debut)) * PPM, 18)}px;background:${couleur(c)}22;border-left-color:${couleur(c)}"><b>${sv ? 'Nouvel horaire' : 'Nouvelle épreuve'}</b>${X.draft.debut}–${X.draft.fin}</div>` : '';
    return `<div class="ex-col ${ro ? 'ro' : ''}" data-j="${j}" style="height:${H}px;background:repeating-linear-gradient(180deg,#f1f5f9 0,#f1f5f9 1px,transparent 1px,transparent ${30 * PPM}px)" ${ro ? '' : `onclick="EXSIM.clicCal(event,${j})"`}>${blocs}${ghost}</div>`;
  }).join('');
  return `<div class="ex-edt"><div class="ex-cls">${cls}</div>
    <div class="ex-cal"><div class="flex items-center gap-2 mb-2 flex-wrap"><span class="ex-dot" style="background:${couleur(c)}"></span><b style="font-size:15px;color:#1A4E8A">${esc(c)}</b>
      <span class="text-xs text-gray-500 font-bold">${effectif(c)} étudiant(s)</span><span style="flex:1"></span>
      ${ro ? '' : `<span class="text-xs text-gray-400">Cliquez dans une journée pour créer une épreuve</span>`}</div>
      <div class="ex-calg" style="grid-template-columns:48px repeat(${s.nbJours},1fr)"><div></div>${Array.from({ length: s.nbJours }, (_, j) => `<div class="ex-calh">${esc(libJour(j))}</div>`).join('')}
      <div class="ex-tcol" style="height:${H}px">${heures.map(m => `<span style="top:${(m - h0()) * PPM}px">${m2h(m)}</span>`).join('')}</div>${cols}</div></div>
    <div class="ex-form" id="exForm">${vForm()}</div></div>`;
}
function choixClasse(c) { X.classeSel = c; X.draft = null; rendreCorps(); }
function clicCal(ev, j) {
  if (lecture() || Date.now() - (X.ignoreClic || 0) < 400) return;
  const r = ev.currentTarget.getBoundingClientRect(), pas = +S().pas || 15;
  let a0 = h0() + Math.floor((ev.clientY - r.top) / PPM / pas) * pas;
  const duree = +S().dureeDefaut || X.derniereDuree;
  let a1 = Math.min(h1(), a0 + duree); if (a1 - a0 < pas) { a0 = Math.max(h0(), h1() - duree); a1 = h1(); }
  X.draft = { id: uid('E'), classe: X.classeSel, jour: j, debut: m2h(a0), fin: m2h(a1), matiere: '', note: '', salles: [], _nouveau: true };
  rendreCorps();
}
function editer(id) { const e = S().epreuves.find(x => x.id === id); if (!e) return; X.draft = JSON.parse(JSON.stringify(e)); X.onglet = 'edt'; X.classeSel = e.classe; rendreTabs(); rendreCorps(); }
function vForm() {
  const D = X.draft, ro = lecture();
  if (!D) return '';
  const pas = +S().pas || 15, opts = []; for (let m = h0(); m <= h1(); m += pas) opts.push(m2h(m));
  [D.debut, D.fin].forEach(h => { if (!opts.includes(h)) opts.push(h); }); opts.sort((a, b) => h2m(a) - h2m(b));
  const dis = ro ? 'disabled' : '', n = effectif(D.classe), err = erreursEpreuve(D), part = partage(D);
  const capTot = D.salles.reduce((t, sa) => t + capSalle(sa.id), 0), manq = manquants(D);
  const mats = matieresDe(D.classe);
  const sallesHtml = S().salles.map(x => {
    const on = D.salles.find(sa => sa.id === x.id), st = etatSalle(x.id, D);
    if (!on) return `<div class="ex-srow ${st.ok ? '' : 'off'}"><label style="display:flex;gap:8px;align-items:center;${st.ok && !ro ? 'cursor:pointer' : ''}"><input type="checkbox" ${st.ok && !ro ? '' : 'disabled'} onchange="EXSIM.dSalle('${esc(x.id)}',true)" style="width:auto">
      <span><b>Salle ${esc(x.num)}</b> <span class="text-gray-400">· ${capSalle(x.id)} pl. · ${esc(x.campus)}</span>${st.ok ? (st.partagee ? `<br><span class="text-xs" style="color:${st.depasse ? '#b91c1c' : '#1d4ed8'};font-weight:700">${st.depasse ? '⚠' : '🔀'} ${esc(st.r)}</span>` : '') : `<br><span class="text-xs" style="color:#b91c1c">⛔ ${esc(st.r)}</span>`}</span></label></div>`;
    const optH = (sel, k, sid) => { const o = []; for (let m = h2m(D.debut); m <= h2m(D.fin); m += pas) o.push(m); if (!o.includes(sel)) o.push(sel); o.sort((a, b) => a - b);
      return `<select class="ex-hsel" ${dis} onchange="EXSIM.dCren('${esc(x.id)}','${esc(sid)}',${k},this.value)">${o.map(m => `<option value="${m2h(m)}" ${m === sel ? 'selected' : ''}>${m2h(m)}</option>`).join('')}</select>`; };
    const opts1 = [], opts2 = [], opts3 = [];
    S().surveillants.filter(v => !on.surv.includes(v.id)).forEach(v0 => {
      const v = aRole(v0.id, 'Backup', D.jour, h2m(D.debut) < MIDI ? 0 : 1) ? { id: v0.id, nom: v0.nom + ' (en backup)' } : v0;
      const t = etatSurv(v.id, D, x.id, [h2m(D.debut), h2m(D.fin)]);
      if (t.ok) { opts1.push(`<option value="${esc(v.id)}">${esc(v.nom)} — toute l'épreuve</option>`); return; }
      const L = libres(v.id, D, x.id), T = trous(on, D);
      const w = L.map(z => [z, interZ([z], T.length ? T : [z]).reduce((s, y) => s + y[1] - y[0], 0)]).sort((p, q) => q[1] - p[1] || (q[0][1] - q[0][0]) - (p[0][1] - p[0][0]))[0];
      if (w) opts2.push(`<option value="${esc(v.id)}|${w[0][0]}|${w[0][1]}">${esc(v.nom)} — relais possible ${m2h(w[0][0])}–${m2h(w[0][1])}</option>`);
      else opts3.push(`<option disabled>${esc(v.nom)} — ${esc(t.r)}</option>`);
    });
    const T = trous(on, D), sug = ro ? [] : suggestions(D, on);
    const planTxt = P => P.map(p => `<b>${esc((surv(p.sid) || { nom: p.sid }).nom)}</b> ${m2h(p.a0)}–${m2h(p.a1)}`).join(' → ');
    const planCode = P => P.map(p => p.sid + '|' + p.a0 + '|' + p.a1).join(';');
    const analyseHtml = !sug.length ? '' : `<div class="ex-sug"><div class="t">💡 Analyse automatique</div>${sug.map(g => `
        <div class="z">Non surveillé de <b>${m2h(g.trou[0])} à ${m2h(g.trou[1])}</b> :</div>
        ${g.plans.map(P => `<div class="p"><span>${P.length > 1 ? 'Relais successifs : ' : P[0].a0 === h2m(D.debut) && P[0].a1 === h2m(D.fin) ? 'Libre toute l\'épreuve : ' : 'Peut prendre le relais : '}${planTxt(P)}</span>
          <button class="ex-b sm ora" onclick="EXSIM.dSugg('${esc(x.id)}','${esc(planCode(P))}')">${P.length > 1 ? 'Appliquer' : 'Ajouter'}</button></div>`).join('')}
        ${g.manque.length ? `<div class="p ko">⛔ Aucun surveillant libre de ${esc(libZ(g.manque))}${g.plans.length ? ' (même avec les relais ci-dessus)' : ''} : ajoutez un surveillant ou ajustez les disponibilités.</div>` : ''}`).join('')}</div>`;
    return `<div class="ex-srow ${st.ok ? '' : 'bad'}" style="border-color:${st.ok ? '#93c5fd' : ''};background:${st.ok ? '#f5f9ff' : ''}">
      <label style="display:flex;gap:8px;align-items:center"><input type="checkbox" checked ${dis} onchange="EXSIM.dSalle('${esc(x.id)}',false)" style="width:auto">
      <span style="flex:1"><b>Salle ${esc(x.num)}</b> <span class="text-gray-500">· ${part[x.id] || 0} étu. / ${capSalle(x.id)} pl.</span></span></label>
      <div class="text-xs" style="display:flex;gap:6px;align-items:center;flex-wrap:wrap;margin:2px 0 4px 26px">👥 Effectif dans cette salle :
        ${ro ? `<b>${part[x.id] || 0}</b>${on.n != null && on.n !== '' ? ' (fixé)' : ' (auto)'}` : `<input type="number" min="0" max="${n}" value="${on.n != null && on.n !== '' ? +on.n : ''}" placeholder="auto (${part[x.id] || 0})" onchange="EXSIM.dEff('${esc(x.id)}',this.value)" style="width:90px;height:28px;font-size:12px">
        <button class="ex-b sm" title="Demi-groupe : la moitié de la classe dans cette salle" onclick="EXSIM.dEff('${esc(x.id)}','demi')">½ groupe</button>
        ${on.n != null && on.n !== '' ? `<button class="ex-b sm" title="Revenir à la répartition automatique" onclick="EXSIM.dEff('${esc(x.id)}','')">auto</button>` : ''}`}</div>
      ${st.ok ? (st.partagee ? `<div class="text-xs" style="color:${st.depasse ? '#b91c1c' : '#1d4ed8'};font-weight:700;${st.depasse ? 'background:#fee2e2;border-radius:8px;padding:4px 8px;' : ''}">${st.depasse ? '⚠ ALERTE CAPACITÉ' : '🔀 Salle partagée'} : ${esc(st.r)}</div>` : '') : `<div class="text-xs" style="color:#b91c1c">⛔ ${esc(st.r)}</div>`}
      <div style="margin-top:4px">${on.surv.map(sid => { const t = etatSurv(sid, D, x.id), w = fen(on, sid, D), rel = !!(on.cren && on.cren[sid]);
        return `<span class="ex-chip ${t.ok ? '' : 'bad'}" title="${esc(t.r || '')}">👁 ${esc((surv(sid) || { nom: sid }).nom)}
          ${rel ? `<span class="ex-rel">relais ${ro ? m2h(w[0]) + '–' + m2h(w[1]) : optH(w[0], 0, sid) + ' à ' + optH(w[1], 1, sid)}</span>` : `<span class="text-gray-400 font-semibold">toute l'épreuve</span>${ro ? '' : `<button title="Ne surveiller qu'une partie de l'épreuve (relais)" onclick="EXSIM.dCren('${esc(x.id)}','${esc(sid)}',-1)">⏱</button>`}`}
          ${t.ok ? '' : ' ⛔'}${ro ? '' : `<button onclick="EXSIM.dSurv('${esc(x.id)}','${esc(sid)}',false)">×</button>`}</span>`; }).join('')}
      ${!on.surv.length ? `<span class="text-xs" style="color:#b45309;font-weight:700">⚠ Un surveillant est requis pour cette salle</span>` : T.length ? `<span class="text-xs" style="color:#b45309;font-weight:700">⚠ Salle non surveillée de ${esc(libZ(T))}</span>` : `<span class="text-xs" style="color:#047857;font-weight:700">✓ Surveillance couverte ${D.debut}–${D.fin}</span>`}</div>
      ${analyseHtml}
      ${ro ? '' : `<select style="margin-top:4px;height:32px;font-size:12px" onchange="if(this.value)EXSIM.dSurv('${esc(x.id)}',this.value,true)"><option value="">+ Ajouter un surveillant (${opts1.length} libre(s) toute l'épreuve${opts2.length ? ', ' + opts2.length + ' en relais' : ''})</option>
        ${opts1.length ? `<optgroup label="Libres toute l'épreuve">${opts1.join('')}</optgroup>` : ''}${opts2.length ? `<optgroup label="Libres sur une partie (relais)">${opts2.join('')}</optgroup>` : ''}${opts3.length ? `<optgroup label="Indisponibles">${opts3.join('')}</optgroup>` : ''}</select>`}</div>`;
  }).join('');
  const ex = S().epreuves.some(e => e.id === D.id);
  return `<div class="ex-card" style="border-color:${couleur(D.classe)}"><h3 style="display:flex;align-items:center;gap:8px"><span style="flex:1">${ex ? 'Épreuve' : 'Nouvelle épreuve'} — ${esc(D.classe)}</span>${ex && !ro ? `<button class="ex-b sm" title="Dupliquer" onclick="document.getElementById('exDupBloc').scrollIntoView({behavior:'smooth'})">⧉ Dupliquer</button>` : ''}<button class="ex-b sm" title="Fermer" onclick="EXSIM.dAnnuler()">✕</button></h3>
    <label class="l" style="margin-top:0">Classe</label><select ${dis} onchange="EXSIM.dSet('classe',this.value,true)">${S().classes.map(c => `<option value="${esc(c.classe)}" ${c.classe === D.classe ? 'selected' : ''}>${esc(c.classe)} · ${effectif(c.classe)} étu.</option>`).join('')}</select>
    <label class="l">Matière / épreuve</label><input type="text" ${dis} list="exMatList" value="${esc(D.matiere)}" oninput="EXSIM.dSet('matiere',this.value)" placeholder="ex : UE 4 — Droit fiscal">
    <datalist id="exMatList">${mats.map(m => `<option value="${esc(m)}">`).join('')}</datalist>
    <label class="l">Nature de l'épreuve</label><div class="flex gap-2 items-center flex-wrap">
      <button class="ex-b sm ${estOral(D) ? '' : 'vio'}" ${dis} onclick="EXSIM.dSet('nature','ecrit',true)">✍ Écrit</button>
      <button class="ex-b sm ${estOral(D) ? 'vio' : ''}" ${dis} onclick="EXSIM.dSet('nature','oral',true)">🗣 Oral</button>
      <span class="text-xs text-gray-500">${estOral(D) ? 'Oral : garde ses salles et surveillants, hors plans de classe et hors optimisation.' : 'Écrit : pris en compte dans l’optimisation et les plans de salle.'}</span></div>
    <div style="display:grid;grid-template-columns:1.3fr 1fr 1fr;gap:8px">
      <div><label class="l">Jour</label><select ${dis} onchange="EXSIM.dSet('jour',+this.value,true)">${Array.from({ length: S().nbJours }, (_, j) => `<option value="${j}" ${j === D.jour ? 'selected' : ''}>${esc(libJour(j))}</option>`).join('')}</select></div>
      <div><label class="l">Début</label><select ${dis} onchange="EXSIM.dSet('debut',this.value,true)">${opts.map(h => `<option ${h === D.debut ? 'selected' : ''}>${h}</option>`).join('')}</select></div>
      <div><label class="l">Fin</label><select ${dis} onchange="EXSIM.dSet('fin',this.value,true)">${opts.map(h => `<option ${h === D.fin ? 'selected' : ''}>${h}</option>`).join('')}</select></div></div>
    <p class="text-xs text-gray-500 mt-1">Durée : ${h2m(D.fin) > h2m(D.debut) ? (x => Math.floor(x / 60) + ' h' + (x % 60 ? ' ' + String(x % 60).padStart(2, '0') : ''))(h2m(D.fin) - h2m(D.debut)) : '—'} · ${n} étudiant(s) · ${capTot} place(s) choisie(s) ${capTot && capTot < n ? '<b style="color:#b91c1c">— places insuffisantes</b>' : ''}</p>
    ${(() => { const fx = D.salles.filter(sa => sa.n != null && sa.n !== ''), som = fx.reduce((t, sa) => t + (+sa.n || 0), 0);
      if (!fx.length) return ''; const auto = D.salles.length > fx.length;
      return som > n ? `<div class="ex-warn">⚠ Effectifs fixés : ${som} étudiant(s) répartis pour ${n} dans la classe.</div>`
        : !auto && som < n ? `<div class="ex-warn">⚠ Effectifs fixés : ${som} étudiant(s) placés sur ${n} — ${n - som} sans salle (demi-groupe volontaire ? sinon ajoutez une salle).</div>` : ''; })()}
    <label class="l">Salles <span class="text-gray-400" style="font-weight:400">— plusieurs classes ou ½ groupes peuvent partager une salle (alerte si la capacité est dépassée) ; « ½ groupe » ou un effectif chiffré répartit la classe entre ses salles</span></label>${sallesHtml || '<p class="text-xs text-gray-400">Aucune salle cochée dans la simulation.</p>'}
    ${blocFormateurs(D)}
    <label class="l">Remarque</label><input type="text" ${dis} value="${esc(D.note || '')}" oninput="EXSIM.dSet('note',this.value)" placeholder="facultatif (calculatrice autorisée, tiers-temps…)">
    ${err.length ? `<div class="ex-err">${err.map(esc).join('<br>')}</div>` : ''}
    ${alertesClasse(D).length ? `<div class="ex-warn">⚠ ${alertesClasse(D).map(esc).join('<br>⚠ ')}</div>` : ''}
    ${!ro && manq.length ? `<div class="ex-warn">À compléter avant validation :<br>${manq.map(esc).join('<br>')}</div>` : ''}
    ${blocDocs(D)}
    ${ro ? '' : `<div class="flex gap-2 flex-wrap mt-3"><button class="ex-b ora" ${err.length || manq.length ? 'disabled' : ''} onclick="EXSIM.dValider()">✔ ${ex ? 'Mettre à jour' : 'Ajouter l\'épreuve'}</button>
      ${ex ? `<button class="ex-b red" onclick="EXSIM.dSupprimer()">Supprimer</button>` : ''}
      <button class="ex-b" onclick="EXSIM.dAnnuler()">Annuler</button></div>
    ${ex ? `<div id="exDupBloc" style="margin-top:22px;padding:18px;border-radius:16px;background:#f8fafd;border:1px solid #e6ecf4">
      <div class="ex-addt" style="font-size:14px">⧉ Dupliquer cette épreuve</div>
      <p class="ex-aide" style="margin-bottom:10px">Même matière et même durée : choisissez la classe, le jour et l'heure de début, puis affectez la salle et le surveillant.</p>
      <div style="display:grid;grid-template-columns:1.4fr 1fr 0.8fr;gap:10px">
        <select id="exDupC">${S().classes.map(c => `<option value="${esc(c.classe)}" ${c.classe === dupClasseDefaut(D) ? 'selected' : ''}>${esc(c.classe)}</option>`).join('')}</select>
        <select id="exDupJ">${Array.from({ length: S().nbJours }, (_, j) => `<option value="${j}" ${j === D.jour ? 'selected' : ''}>${esc(libJour(j))}</option>`).join('')}</select>
        <select id="exDupH">${opts.filter(h => h2m(h) + h2m(D.fin) - h2m(D.debut) <= h1()).map(h => `<option ${h === D.debut ? 'selected' : ''}>${h}</option>`).join('')}</select></div>
      <button class="ex-b pri" style="margin-top:10px;width:100%;justify-content:center" onclick="EXSIM.dDupliquer()">⧉ Créer la copie</button></div>` : ''}`}</div>`;
}
function glisser(ev, id) {
  if (lecture() || ev.button !== 0) return;
  const el = ev.currentTarget, e = S().epreuves.find(x => x.id === id); if (!e) return;
  ev.preventDefault();
  const r0 = el.getBoundingClientRect(), dy = ev.clientY - r0.top, x0 = ev.clientX, y0 = ev.clientY;
  const duree = h2m(e.fin) - h2m(e.debut), pas = +S().pas || 15;
  let gh = null, lab = null, cible = null;
  const calc = (cx, cy) => {
    const col = document.elementsFromPoint(cx, cy).find(n => n.classList && n.classList.contains('ex-col'));
    if (!col) return null;
    const rc = col.getBoundingClientRect();
    let a0 = h0() + Math.round((cy - dy - rc.top) / PPM / pas) * pas;
    a0 = Math.max(h0(), Math.min(h1() - duree, a0));
    return { col, rc, jour: +col.dataset.j, a0 };
  };
  const nettoie = () => document.querySelectorAll('.ex-col.drop').forEach(n => n.classList.remove('drop'));
  const mv = m => {
    if (!gh && Math.hypot(m.clientX - x0, m.clientY - y0) < 6) return;
    if (!gh) {
      gh = el.cloneNode(true); gh.classList.add('ex-ghost'); gh.classList.remove('sel', 'err', 'warn');
      gh.removeAttribute('onpointerdown'); gh.removeAttribute('onclick');
      Object.assign(gh.style, { width: r0.width + 'px', height: r0.height + 'px', background: '#fff', right: 'auto' });
      lab = document.createElement('div'); lab.className = 'ex-gt'; gh.prepend(lab);
      document.body.appendChild(gh); el.classList.add('dragging');
    }
    const c = calc(m.clientX, m.clientY); nettoie();
    if (c) {
      c.col.classList.add('drop');
      Object.assign(gh.style, { left: (c.rc.left + 4) + 'px', width: (c.rc.width - 8) + 'px', top: (c.rc.top + (c.a0 - h0()) * PPM) + 'px' });
      lab.textContent = `→ ${libJour(c.jour)} · ${m2h(c.a0)}–${m2h(c.a0 + duree)}`;
    } else { Object.assign(gh.style, { left: (m.clientX - 20) + 'px', top: (m.clientY - dy) + 'px' }); lab.textContent = 'Déposez sur une journée'; }
    cible = c;
  };
  const up = () => {
    document.removeEventListener('pointermove', mv); document.removeEventListener('pointerup', up); nettoie();
    if (!gh) { editer(id); return; }
    gh.remove(); el.classList.remove('dragging'); X.ignoreClic = Date.now();
    if (!cible || (cible.jour === e.jour && m2h(cible.a0) === e.debut)) return;
    const D = JSON.parse(JSON.stringify(e)); D.jour = cible.jour; D.debut = m2h(cible.a0); D.fin = m2h(cible.a0 + duree);
    if (!erreursEpreuve(D).length && !manquants(D).length) {
      S().epreuves[S().epreuves.findIndex(x => x.id === id)] = D;
      S().epreuves.sort((a, b) => a.jour - b.jour || h2m(a.debut) - h2m(b.debut));
      X.draft = null; modifie(); rendreTabs(); rendreCorps(); msg(`Épreuve déplacée : ${libJour(D.jour)} · ${D.debut}–${D.fin}`);
    } else {
      X.draft = D; rendreCorps();
      msg('Déplacement à confirmer : la salle ou un surveillant n\'est pas disponible sur ce créneau. Ajustez à droite puis validez.', false);
    }
  };
  document.addEventListener('pointermove', mv); document.addEventListener('pointerup', up);
}
const majForm = () => { const f = $('exForm'); if (f) f.innerHTML = vForm(); };
function dSet(k, v, rer) {
  X.draft[k] = v;
  if (k === 'classe') X.classeSel = v;
  if (k === 'debut' && h2m(X.draft.fin) <= h2m(v)) X.draft.fin = m2h(Math.min(h1(), h2m(v) + X.derniereDuree));
  if (rer) rendreCorps();
}
function dEff(id, v) {
  const sa = X.draft.salles.find(x => x.id === id); if (!sa) return;
  const n = effectif(X.draft.classe);
  if (v === 'demi') sa.n = Math.ceil(n / 2);
  else if (v === '' || v == null) delete sa.n;
  else sa.n = Math.max(0, Math.round(+v) || 0);
  majForm();
}
function dSalle(id, on) { const D = X.draft; if (on) D.salles.push({ id, surv: [] }); else D.salles = D.salles.filter(sa => sa.id !== id); majForm(); }
function dSurv(sid, v, on) {
  const sa = X.draft.salles.find(x => x.id === sid); if (!sa) return;
  const [id, a0, a1] = String(v).split('|');
  if (on) {
    if (!sa.surv.includes(id)) sa.surv.push(id);
    if (a0 !== undefined && !(+a0 <= h2m(X.draft.debut) && +a1 >= h2m(X.draft.fin))) { sa.cren = sa.cren || {}; sa.cren[id] = [m2h(+a0), m2h(+a1)]; }
  } else { sa.surv = sa.surv.filter(x => x !== id); if (sa.cren) delete sa.cren[id]; }
  majForm();
}
// k = 0/1 : début/fin du relais ; k = -1 : passer un surveillant « toute l'épreuve » en relais (créneau libre le plus utile)
function dCren(salleId, sid, k, val) {
  const D = X.draft, sa = D.salles.find(x => x.id === salleId); if (!sa) return;
  sa.cren = sa.cren || {};
  if (k === -1) {
    const autres = Object.assign({}, sa, { surv: sa.surv.filter(x => x !== sid) }), T = trous(autres, D);
    const z = T[0] || [h2m(D.debut), h2m(D.fin)];
    sa.cren[sid] = [m2h(z[0]), m2h(z[1])];
    majForm(); return;   // reste affiché en relais pour qu'on règle les heures
  } else {
    const w = (sa.cren[sid] || [D.debut, D.fin]).slice(); w[k] = val;
    if (h2m(w[1]) <= h2m(w[0])) { msg('Relais : l\'heure de fin doit être après l\'heure de début.', false); majForm(); return; }
    sa.cren[sid] = w;
  }
  const w = sa.cren[sid];
  if (h2m(w[0]) <= h2m(D.debut) && h2m(w[1]) >= h2m(D.fin)) delete sa.cren[sid];   // toute l'épreuve → plus un relais
  majForm();
}
function dSugg(salleId, code) {
  const sa = X.draft.salles.find(x => x.id === salleId); if (!sa) return;
  code.split(';').forEach(c => dSurvSilencieux(sa, c));
  majForm(); msg('Surveillance ajoutée ✓ — vérifiez puis validez l\'épreuve.');
}
function dSurvSilencieux(sa, c) {
  const [id, a0, a1] = c.split('|'); if (!id) return;
  if (!sa.surv.includes(id)) sa.surv.push(id);
  if (+a0 <= h2m(X.draft.debut) && +a1 >= h2m(X.draft.fin)) { if (sa.cren) delete sa.cren[id]; }
  else { sa.cren = sa.cren || {}; sa.cren[id] = [m2h(+a0), m2h(+a1)]; }
}
function manquants(D) {
  const m = [];
  if (!D.salles.length) m.push('• Affectez au moins une salle.');
  D.salles.forEach(sa => { const T = trous(sa, D); if (!sa.surv.length) m.push(`• Salle ${salle(sa.id).num} : affectez au moins un surveillant.`);
    else if (T.length) m.push(`• Salle ${salle(sa.id).num} : personne ne surveille de ${libZ(T)} (voir 💡 l'analyse automatique).`); });
  return m;
}
function dValider() {
  const D = X.draft, err = erreursEpreuve(D).concat(manquants(D)); if (err.length) { majForm(); return; }
  delete D._nouveau; D.matiere = String(D.matiere || '').trim();
  const i = S().epreuves.findIndex(e => e.id === D.id);
  if (i >= 0) S().epreuves[i] = D; else S().epreuves.push(D);
  S().epreuves.sort((a, b) => a.jour - b.jour || h2m(a.debut) - h2m(b.debut));
  X.derniereDuree = h2m(D.fin) - h2m(D.debut); X.draft = null; modifie(); rendreTabs(); rendreCorps();
}
function dSupprimer() { if (!confirm('Supprimer cette épreuve ?')) return; S().epreuves = S().epreuves.filter(e => e.id !== X.draft.id); X.draft = null; modifie(); rendreTabs(); rendreCorps(); }
function dAnnuler() { X.draft = null; rendreCorps(); }
// classe proposée pour la copie : la première classe qui n'a pas encore d'épreuve sur ce créneau
function dupClasseDefaut(D) {
  const a0 = h2m(D.debut), a1 = h2m(D.fin);
  const libre = S().classes.find(c => c.classe !== D.classe && !S().epreuves.some(e => e.classe === c.classe && e.jour === D.jour && ov(a0, a1, h2m(e.debut), h2m(e.fin))));
  return (libre || S().classes.find(c => c.classe !== D.classe) || { classe: D.classe }).classe;
}
function dDupliquer() {
  const src = S().epreuves.find(e => e.id === X.draft.id) || X.draft;
  const D = JSON.parse(JSON.stringify(src)); D.id = uid('E'); D._nouveau = true;
  D.classe = ($('exDupC') || {}).value || D.classe; D.jour = +(($('exDupJ') || {}).value ?? D.jour);
  const hd = ($('exDupH') || {}).value; if (hd) { const du = h2m(D.fin) - h2m(D.debut); D.debut = hd; D.fin = m2h(h2m(hd) + du); }
  ouvrirCopie(D);
}
// Copie rapide depuis le calendrier : même classe, même jour, juste après l'original (ou même horaire si la journée est finie)
function dupRapide(id) {
  if (lecture()) return;
  const src = S().epreuves.find(e => e.id === id); if (!src) return;
  const D = JSON.parse(JSON.stringify(src)); D.id = uid('E'); D._nouveau = true;
  const du = h2m(src.fin) - h2m(src.debut);
  if (h2m(src.fin) + du <= h1()) { D.debut = src.fin; D.fin = m2h(h2m(src.fin) + du); }
  ouvrirCopie(D);
}
function ouvrirCopie(D) {
  // on garde la salle et les surveillants seulement s'ils sont libres sur le nouveau créneau
  D.salles.forEach(sa => { delete sa.cren; });   // relais propres au créneau d'origine
  D.salles = D.salles.filter(sa => etatSalle(sa.id, D).ok).map(sa => Object.assign({ id: sa.id, surv: sa.surv.filter(v => etatSurv(v, D, sa.id).ok) }, sa.n != null && sa.n !== '' ? { n: sa.n } : {}));
  X.draft = D; X.classeSel = D.classe; X.onglet = 'edt'; rendreTabs(); rendreCorps();
  msg(`Copie pour ${D.classe} (${libJour(D.jour)} ${D.debut}–${D.fin}) : choisissez la salle et le surveillant, puis validez.`);
}

/* ---------- 5 bis. Formateurs, sujets & corrigés (remplace « Suivi EXB ») ---------- */
async function chargerSuivi() {
  X.suivi = {}; if (!X.id) return;
  try { const r = await api('exsim', { op: 'suivi', id: X.id }); if (r.success) X.suivi = r.data || {}; } catch (e) {}
}
const suiviDe = id => (X.suivi || {})[id] || {};
const peutSuivre = () => !!X.ecriture;
function rafraichirSuivi() { if (X.onglet === 'edt') majForm(); else rendreCorps(); rendreTabs(); }
// formateurs : modifiables même semaine terminée (n'influent pas sur les conflits)
function dForm(id, on) {
  const D = X.draft; if (!D || !peutSuivre() || !id) return;
  const f = (X.ref.formateurs || []).find(x => x.id === id);
  D.formateurs = (D.formateurs || []).filter(x => x.id !== id);
  if (on && f) D.formateurs.push({ id: f.id, nom: f.nom, email: f.email || '' });
  if (lecture()) { const e = S().epreuves.find(x => x.id === D.id); if (e) { e.formateurs = JSON.parse(JSON.stringify(D.formateurs)); modifie(); } }
  majForm();
}
// affectation directe depuis l'onglet Suivi (plusieurs formateurs possibles)
function suiviForm(epId, fid, on) {
  if (!peutSuivre() || !fid) return;
  const e = S().epreuves.find(x => x.id === epId), f = (X.ref.formateurs || []).find(x => x.id === fid); if (!e) return;
  e.formateurs = (e.formateurs || []).filter(x => x.id !== fid);
  if (on && f) e.formateurs.push({ id: f.id, nom: f.nom, email: f.email || '' });
  if (X.draft && X.draft.id === epId) X.draft.formateurs = JSON.parse(JSON.stringify(e.formateurs));
  modifie(); rendreTabs(); rendreCorps();
}
function selectFormateurs(classe, matiere, deja, onchange) {
  const tous = X.ref.formateurs || [], nc = norm(classe), nm = norm(matiere || '');
  const pres = f => norm(f.classes || '').split(',').some(c => c.trim() && c.trim() === nc) || (nm && norm(f.matieres || '').includes(nm));
  const dispo = tous.filter(f => !deja.some(x => x.id === f.id)), A = dispo.filter(pres), B = dispo.filter(f => !pres(f));
  const opt = f => `<option value="${esc(f.id)}">${esc(f.nom)}${f.email ? '' : ' — sans e-mail'}</option>`;
  return `<select style="margin-top:4px;height:30px;font-size:12px;min-width:170px" onchange="${onchange}"><option value="">+ ${deja.length ? 'Ajouter' : 'Affecter'} un formateur</option>${A.length ? `<optgroup label="Intervient dans cette classe / matière">${A.map(opt).join('')}</optgroup>` : ''}<optgroup label="${A.length ? 'Autres formateurs' : 'Formateurs'}">${B.map(opt).join('')}</optgroup></select>`;
}
function blocFormateurs(D) {
  const ok = peutSuivre(), L = D.formateurs || [], tous = X.ref.formateurs || [], nc = norm(D.classe), nm = norm(D.matiere || '');
  const pres = f => norm(f.classes || '').split(',').some(c => c.trim() && c.trim() === nc) || (nm && norm(f.matieres || '').includes(nm));
  const dispo = tous.filter(f => !L.some(x => x.id === f.id)), A = dispo.filter(pres), B = dispo.filter(f => !pres(f));
  const opt = f => `<option value="${esc(f.id)}">${esc(f.nom)}${f.email ? '' : ' — sans e-mail'}</option>`;
  return `<label class="l">Formateur(s) de l'épreuve</label>
    <div>${L.map(f => { const r = tous.find(x => x.id === f.id) || f; return `<span class="ex-chip ${r.email ? '' : 'bad'}" title="${esc(r.email || 'Aucune adresse e-mail : pas de relance possible')}">🎓 ${esc(r.nom)}${r.email ? '' : ' ⚠'}${ok ? `<button onclick="EXSIM.dForm('${esc(f.id)}',false)">×</button>` : ''}</span>`; }).join('') || '<span class="text-xs" style="color:#b45309;font-weight:700">⚠ Aucun formateur : pas de relance pour le sujet</span>'}</div>
    ${ok ? `<select style="margin-top:4px;height:32px;font-size:12px" onchange="EXSIM.dForm(this.value,true)"><option value="">+ Ajouter un formateur</option>${A.length ? `<optgroup label="Intervient dans cette classe / matière">${A.map(opt).join('')}</optgroup>` : ''}<optgroup label="${A.length ? 'Autres formateurs' : 'Formateurs'}">${B.map(opt).join('')}</optgroup></select>` : ''}`;
}
function ligneDoc(ep, type, compact) {
  const su = suiviDe(ep.id), f = su[type], lib = type === 'sujet' ? 'sujet' : 'corrigé', ok = peutSuivre();
  if (f) return `<span style="white-space:nowrap"><a href="${esc(f.url)}" target="_blank" style="color:#047857;font-weight:800">✓ ${compact ? 'Voir' : '📄 ' + esc(f.nom)}</a>${ok ? ` <button class="ex-b sm" style="height:26px;padding:0 8px" title="Remplacer" onclick="EXSIM.docChoisir('${ep.id}','${type}')">↻</button><button class="ex-b sm" style="height:26px;padding:0 8px;color:#b91c1c" title="Retirer" onclick="EXSIM.docRetirer('${ep.id}','${type}')">×</button>` : ''}</span>`;
  return ok ? `<button class="ex-b sm" style="height:28px;color:#b91c1c" onclick="EXSIM.docChoisir('${ep.id}','${type}')">📎 ${compact ? 'Déposer' : 'Déposer le ' + lib}</button>` : '<b style="color:#b91c1c">✗ Manquant</b>';
}
const txtRelances = su => { const R = su.relances || []; return R.length ? `${R.length} relance(s) · dernière le ${R[R.length - 1].le.slice(8, 10)}/${R[R.length - 1].le.slice(5, 7)}` : 'Aucune relance'; };
function blocDocs(D) {
  const enr = X.id && !D._nouveau && S().epreuves.some(e => e.id === D.id);
  if (!enr) return `<div class="ex-warn" style="margin-top:14px">📎 Sujet et corrigé : ajoutez l'épreuve puis enregistrez la simulation pour pouvoir les déposer.</div>`;
  const su = suiviDe(D.id), ok = peutSuivre();
  return `<div style="margin-top:16px;padding:14px;border-radius:14px;background:#f8fafd;border:1px solid #e6ecf4">
    <div class="ex-addt" style="font-size:13px;margin-bottom:8px">📚 Sujet & corrigé <span class="text-xs text-gray-400" style="font-weight:600">(GED › Examens blancs)</span></div>
    <div style="display:grid;grid-template-columns:80px 1fr;gap:8px;align-items:center;font-size:13px">
      <b>Sujet</b><div>${ligneDoc(D, 'sujet')}</div><b>Corrigé</b><div>${ligneDoc(D, 'corrige')}</div>
      <b>Impression</b><label style="display:flex;gap:6px;align-items:center"><input type="checkbox" style="width:auto" ${su.imprime ? 'checked' : ''} ${ok ? '' : 'disabled'} onchange="EXSIM.docImprime('${D.id}',this.checked)"> Copies imprimées</label>
      <b>Validation</b><label style="display:flex;gap:6px;align-items:center"><input type="checkbox" style="width:auto" ${su.valide ? 'checked' : ''} ${ok ? '' : 'disabled'} onchange="EXSIM.valider('${D.id}',this.checked)"> Épreuve validée${su.validePar ? ` <span class="text-xs text-gray-400">(${esc(su.validePar)})</span>` : ''}</label>
      <b>Relances</b><div class="text-xs text-gray-500">${esc(txtRelances(su))}${su.sujet ? ' · terminées (sujet reçu)' : ''}${ok && !su.sujet && (D.formateurs || []).length ? ` <button class="ex-b sm" style="height:26px;margin-left:6px" onclick="EXSIM.relancer('${D.id}')">✉ Relancer maintenant</button>` : ''}</div></div></div>`;
}
// enregistre la simulation si besoin (le serveur doit connaître l épreuve)
async function avantSuivi() { if (!X.dirty && X.id) return true; return await enregistrer(); }
function docChoisir(epId, type) {
  // le sélecteur s ouvre tout de suite (sinon le navigateur le bloque après un appel réseau) ; enregistrement au moment de l envoi
  const i = document.createElement('input'); i.type = 'file'; i.accept = '.pdf,.doc,.docx,.odt,.xls,.xlsx,.ods,.ppt,.pptx,.zip,image/*';
  i.onchange = () => docEnvoyer(epId, type, i.files[0]); i.click();
}
async function docEnvoyer(epId, type, f) {
  if (!f) return;
  if (f.size > 25 * 1024 * 1024) { msg('Fichier trop volumineux (25 Mo maximum).', false); return; }
  if (!(await avantSuivi())) return;
  msg(`Envoi du ${type === 'sujet' ? 'sujet' : 'corrigé'} vers la GED…`);
  try {
    const b64 = await new Promise((ok, ko) => { const r = new FileReader(); r.onload = () => ok(String(r.result).split(',')[1]); r.onerror = () => ko(new Error('lecture du fichier impossible')); r.readAsDataURL(f); });
    const r = await api('exsim', { op: 'docDeposer', id: X.id, epId, type, base64Data: b64, mimeType: f.type || 'application/octet-stream', fileName: f.name });
    if (!r.success) { msg(r.message, false); return; }
    X.suivi[epId] = r.data; msg(`${type === 'sujet' ? 'Sujet' : 'Corrigé'} enregistré dans la GED ✓`); rafraichirSuivi();
  } catch (e) { msg('Envoi impossible : ' + e.message, false); }
}
async function docRetirer(epId, type) {
  if (!confirm(`Retirer le ${type === 'sujet' ? 'sujet' : 'corrigé'} ? Le fichier sera placé dans la corbeille du Drive.`)) return;
  const r = await api('exsim', { op: 'docRetirer', id: X.id, epId, type }); if (!r.success) { msg(r.message, false); return; }
  X.suivi[epId] = r.data; msg('Document retiré ✓'); rafraichirSuivi();
}
async function valider(epId, v) {
  if (!(await avantSuivi())) { rafraichirSuivi(); return; }
  const r = await api('exsim', { op: 'valider', id: X.id, epId, valeur: v ? 'true' : 'false' }); if (!r.success) { msg(r.message, false); rafraichirSuivi(); return; }
  X.suivi[epId] = r.data; msg(v ? 'Épreuve validée ✓' : 'Épreuve remise à valider'); rafraichirSuivi();
}
async function docImprime(epId, v) {
  if (!(await avantSuivi())) { rafraichirSuivi(); return; }
  const r = await api('exsim', { op: 'imprime', id: X.id, epId, valeur: v ? 'true' : 'false' }); if (!r.success) { msg(r.message, false); rafraichirSuivi(); return; }
  X.suivi[epId] = r.data; rafraichirSuivi();
}
async function relancer(epId) {
  if (!(await avantSuivi())) return;
  if (!confirm('Envoyer maintenant le mail de demande de sujet et corrigé au(x) formateur(s) de cette épreuve ?')) return;
  const r = await api('exsim', { op: 'relancer', id: X.id, epId }); if (!r.success) { msg(r.message, false); return; }
  X.suivi[epId] = r.data; msg('Mail envoyé au(x) formateur(s) ✓'); rafraichirSuivi();
}
function setRelances(v) { if (!X.ecriture) return; S().relances = !!v; modifie(); rendreCorps(); }
// contrôles de la checklist : [clé, libellé, ok?]
function controles(e) {
  const su = suiviDe(e.id);
  return [['form', 'Formateur', (e.formateurs || []).length > 0], ['salle', 'Salle', e.salles.length > 0], ['surv', 'Surveillant', e.salles.length > 0 && e.salles.every(sa => sa.surv.length && !trous(sa, e).length)],
    ['sujet', 'Sujet', !!su.sujet], ['corrige', 'Corrigé', !!su.corrige], ['imprime', 'Impression', !!su.imprime], ['valide', 'Validation', !!su.valide]];
}
const nbManquants = () => S().epreuves.reduce((t, e) => t + controles(e).filter(c => !c[2]).length, 0);
function vSuivi() {
  const s = S(), ok = peutSuivre(), seul = !!X.suiviManq;
  const C = s.classes.map(c => ({ c, E: s.epreuves.filter(e => e.classe === c.classe).sort((a, b) => a.jour - b.jour || h2m(a.debut) - h2m(b.debut)) })).filter(x => x.E.length);
  const NB = 7, tot = s.epreuves.length * NB, manq = nbManquants(), pct = tot ? Math.round((tot - manq) / tot * 100) : 0;
  const parType = ['form', 'salle', 'surv', 'sujet', 'corrige', 'imprime', 'valide'].map((k, i) => [['Formateurs', 'Salles', 'Surveillants', 'Sujets', 'Corrigés', 'Impressions', 'Validations'][i], s.epreuves.filter(e => !controles(e)[i][2]).length]);
  const ic = b => b ? '<span style="color:#047857;font-weight:900">✓</span>' : '<span style="color:#b91c1c;font-weight:900">✗</span>';
  const barre = p => `<div style="height:8px;border-radius:99px;background:#eef2f7;overflow:hidden"><div style="height:100%;width:${p}%;background:${p === 100 ? '#059669' : p >= 60 ? '#F26522' : '#dc2626'}"></div></div>`;
  const tete = `<div class="ex-card"><div class="flex flex-wrap gap-4 items-center">
      <div style="flex:1;min-width:260px"><h3 style="margin-bottom:6px">📋 Suivi de la session — ${pct} % prêt</h3>${barre(pct)}
        <div class="flex flex-wrap gap-2 mt-3">${parType.map(([l, n]) => `<span class="ex-chip ${n ? 'bad' : ''}">${n ? '✗ ' + n + ' ' + l.toLowerCase() + ' manquant(e)s' : '✓ ' + l}</span>`).join('')}</div></div>
      <div style="min-width:260px;font-size:13px">
        <label style="display:flex;gap:8px;align-items:center;font-weight:700"><input type="checkbox" style="width:auto" ${s.relances !== false ? 'checked' : ''} ${ok ? '' : 'disabled'} onchange="EXSIM.setRelances(this.checked)"> Relances automatiques des formateurs</label>
        <p class="text-xs text-gray-500 mt-1" style="line-height:1.5">Mail à J-30, J-14 puis chaque jour jusqu'à la veille (« Pour rappel »), envoyé à 8 h tant que le sujet n'est pas déposé. Plusieurs formateurs = un seul mail commun.</p>
        <label style="display:flex;gap:8px;align-items:center;margin-top:8px"><input type="checkbox" style="width:auto" ${seul ? 'checked' : ''} onchange="EXSIM.suiviManq(this.checked)"> Afficher seulement les épreuves incomplètes</label></div></div>
      ${!X.id || X.dirty ? '<div class="ex-warn" style="margin-bottom:0">Modifications non enregistrées : elles seront enregistrées automatiquement au prochain dépôt, validation ou relance (ou avec 💾 Enregistrer) — les relances automatiques ne voient que la version enregistrée.</div>' : ''}
      ${!s.lundi ? '<div class="ex-warn" style="margin-bottom:0">Semaine non renseignée (onglet Paramètres) : aucune relance ne peut être datée.</div>' : ''}</div>`;
  if (!C.length) return tete + '<div class="ex-card">Aucune épreuve planifiée.</div>';
  return tete + C.map(({ c, E }) => {
    const m = E.reduce((t, e) => t + controles(e).filter(x => !x[2]).length, 0), p = Math.round((E.length * NB - m) / (E.length * NB) * 100);
    const L = seul ? E.filter(e => controles(e).some(x => !x[2])) : E;
    if (seul && !L.length) return '';
    return `<div class="ex-card"><div class="flex items-center gap-3 flex-wrap mb-2"><span class="ex-dot" style="background:${couleur(c.classe)}"></span><b style="font-size:15px;color:#1A4E8A">${esc(c.classe)}</b>
        <span class="text-xs text-gray-500 font-bold">${E.length} épreuve(s)</span><span class="ex-badge" style="background:${m ? '#fef2f2' : '#ecfdf5'};color:${m ? '#b91c1c' : '#047857'}">${m ? m + ' élément(s) manquant(s)' : '✓ Complet'}</span>
        <div style="flex:1;min-width:120px">${barre(p)}</div><b style="font-size:13px">${p} %</b></div>
      <div style="overflow-x:auto"><table class="ex-tbl"><thead><tr><th>Épreuve</th><th>Date</th><th>Formateur(s)</th><th>Salle</th><th>Surv.</th><th>Sujet</th><th>Corrigé</th><th>Imprimé</th><th>Validé</th><th>Relances</th></tr></thead><tbody>
      ${L.map(e => { const k = controles(e), su = suiviDe(e.id);
        return `<tr><td><a href="#" onclick="event.preventDefault();EXSIM.editer('${e.id}')" style="color:#1A4E8A;font-weight:800">${esc(e.matiere || 'Épreuve')}</a></td>
          <td style="white-space:nowrap">${esc(libJour(e.jour))}<br><span class="text-xs text-gray-500">${e.debut}–${e.fin}</span></td>
          <td style="min-width:190px">${(e.formateurs || []).map(f => `<span class="ex-chip ${f.email ? '' : 'bad'}" title="${esc(f.email || 'Aucune adresse e-mail : pas de relance possible')}">🎓 ${esc(f.nom)}${f.email ? '' : ' ⚠'}${ok ? `<button onclick="EXSIM.suiviForm('${e.id}','${esc(f.id)}',false)">×</button>` : ''}</span>`).join('') || '<b style="color:#b91c1c">✗ À affecter</b>'}
            ${ok ? '<br>' + selectFormateurs(e.classe, e.matiere, e.formateurs || [], `EXSIM.suiviForm('${e.id}',this.value,true)`) : ''}</td>
          <td>${k[1][2] ? e.salles.map(sa => esc(salle(sa.id).num)).join(', ') : ic(false)}</td><td>${ic(k[2][2])}</td>
          <td>${ligneDoc(e, 'sujet', true)}</td><td>${ligneDoc(e, 'corrige', true)}</td>
          <td><input type="checkbox" style="width:auto" ${su.imprime ? 'checked' : ''} ${ok ? '' : 'disabled'} onchange="EXSIM.docImprime('${e.id}',this.checked)"></td>
          <td style="white-space:nowrap"><label style="display:flex;gap:5px;align-items:center;font-size:12px;font-weight:800;color:${su.valide ? '#047857' : '#94a3b8'}" title="${esc(su.validePar || '')}"><input type="checkbox" style="width:auto" ${su.valide ? 'checked' : ''} ${ok ? '' : 'disabled'} onchange="EXSIM.valider('${e.id}',this.checked)"> ${su.valide ? 'Validé' : 'À valider'}</label></td>
          <td class="text-xs text-gray-500" style="white-space:nowrap">${esc(txtRelances(su))}${ok && !su.sujet && k[0][2] ? `<br><button class="ex-b sm" style="height:24px;margin-top:3px" onclick="EXSIM.relancer('${e.id}')">✉ Relancer</button>` : ''}</td></tr>`; }).join('')}
      </tbody></table></div></div>`;
  }).join('');
}

/* ---------- 6. Vue globale ---------- */
function affectations(version, optX) { // lignes {jour,a0,a1,salleId,parts:[{classe,matiere,n,epId}],surv[]} ; optX = résultat d'audit/pré-audit à afficher
  const s = S(), R = [], src = optX || (version === 'optim' && s.optim), opt = src && src.groupes;
  const dansOptim = new Set(opt ? src.epIds : []);
  s.epreuves.forEach(e => {
    if (dansOptim.has(e.id)) return;
    const pt = partage(e);
    e.salles.forEach(sa => R.push({ jour: e.jour, a0: h2m(e.debut), a1: h2m(e.fin), salleId: sa.id, parts: [{ classe: e.classe, matiere: e.matiere, n: pt[sa.id] || 0, epId: e.id, a0: h2m(e.debut), a1: h2m(e.fin) }], surv: sa.surv, cren: sa.cren, note: e.note }));
  });
  if (opt) opt.forEach(g => R.push({ jour: g.jour, a0: g.a0, a1: g.a1, salleId: g.salleId, parts: g.parts, surv: g.surv || [], cren: g.cren, groupe: g.id }));
  return R.sort((a, b) => a.jour - b.jour || a.a0 - b.a0);
}
/* ---------- grilles demi-journées (classes × jours / jours × classes) ---------- */
const MIDI = 12 * 60; // une épreuve qui commence avant 12 h est « matin »
const DEMI = ['Matin', 'Après-midi'];
function celluleEp(classe, jour, demi, R, court) {   // court : horaires + matière seulement (aperçu Optimisation & plans)
  return S().epreuves.filter(e => e.classe === classe && e.jour === jour && (h2m(e.debut) < MIDI ? 0 : 1) === demi)
    .sort((a, b) => h2m(a.debut) - h2m(b.debut))
    .map(e => { const L = court ? [] : R.filter(r => r.parts.some(p => p.epId === e.id));
      const lieux = L.map(r => 'Salle ' + salle(r.salleId).num + (r.parts.length > 1 ? ' avec ' + [...new Set(r.parts.filter(p => p.epId !== e.id).map(p => p.classe))].join(', ') : '') + (r.surv.length ? ' (' + nomsSurv(r.surv, r) + ')' : '')).join(', ');
      return { e, txt: `${e.matiere || 'Épreuve'}\n${e.debut} – ${e.fin}${lieux ? '\n' + lieux : ''}` }; });
}
// mode 'cj' : lignes = classes (bloc matin puis bloc après-midi), colonnes = jours
// mode 'jc' : lignes = jours (matin / après-midi), colonnes = classes
function grille(mode, optX) {
  const s = S(), R = optX ? affectations('optim', optX) : affectations(s.optim ? X.etatVersion : 'init'), J = Array.from({ length: s.nbJours }, (_, j) => j);
  if (mode === 'cj') return { cols: J.map(libJour), groupes: DEMI.map((d, k) => ({ titre: d, demi: k,
    lignes: s.classes.map(c => ({ lab: c.classe, coul: couleur(c.classe), cells: J.map(j => celluleEp(c.classe, j, k, R, !!optX)) }))
      .filter(l => l.cells.some(L => L.length)) })).filter(g => g.lignes.length) }; // classes sans épreuve sur la demi-journée masquées
  return { cols: s.classes.map(c => c.classe), colCoul: s.classes.map(c => couleur(c.classe)), groupes: J.map(j => ({ titre: libJour(j),
    lignes: DEMI.map((d, k) => ({ lab: d, cells: s.classes.map(c => celluleEp(c.classe, j, k, R, !!optX)) })) })) };
}
function vGrille(mode, optX) {
  const G = grille(mode, optX), n = G.cols.length, dnd = !optX && !lecture();
  if (!n || !G.groupes.length) return '<div class="ex-card">Rien à afficher : ajoutez des classes et des épreuves.</div>';
  // conflits (rouge) et alertes (orange) de chaque épreuve, affichés sur le créneau même
  const an = optX ? null : analyse(), pb = id => an ? { c: an.conflits.filter(x => x.ids.includes(id)).map(x => x.txt), a: an.alertes.filter(x => x.ids.includes(id)).map(x => x.txt) } : { c: [], a: [] };
  const nbC = an ? S().epreuves.filter(e => pb(e.id).c.length).length : 0, nbA = an ? S().epreuves.filter(e => { const q = pb(e.id); return !q.c.length && q.a.length; }).length : 0;
  const badge = (txt, coul, L) => `<span title="${esc(L.join('\n'))}" style="float:right;margin:-1px -2px 0 4px;width:17px;height:17px;border-radius:50%;background:${coul};color:#fff;font-weight:900;font-size:12px;line-height:17px;text-align:center;box-shadow:0 0 0 2px #fff">${txt}</span>`;
  const th = G.cols.map((c, i) => `<th style="min-width:130px">${G.colCoul ? `<span class="ex-dot" style="display:inline-block;background:${G.colCoul[i]}"></span> ` : ''}${esc(c)}</th>`).join('');
  const corps = G.groupes.map(g => `<tr><td colspan="${n + 1}" style="background:#1A4E8A;color:#fff;font-weight:800;font-size:12px;letter-spacing:.05em;text-transform:uppercase;padding:7px 12px">${esc(g.titre)}</td></tr>` +
    g.lignes.map((l, li) => `<tr><td style="font-weight:800;white-space:nowrap;border-left:4px solid ${l.coul || '#F26522'}">${esc(l.lab)}</td>${l.cells.map((L, ci) => `<td style="vertical-align:top;${dnd ? 'min-height:40px;height:44px' : ''}" ${dnd ? (z => `ondragover="event.preventDefault();this.style.background='#eef2ff'" ondragleave="this.style.background=''" ondrop="EXSIM.grDrop(event,'${esc(z.c)}',${z.j},${z.d})"`)(mode === 'cj' ? { c: l.lab, j: ci, d: g.demi } : { c: G.cols[ci], j: G.groupes.indexOf(g), d: li }) : ''}>${L.map(x => {
      const c = couleur(x.e.classe), t = x.txt.split('\n'), q = pb(x.e.id), cadre = q.c.length ? 'outline:2px solid #dc2626;' : q.a.length ? 'outline:2px solid #f59e0b;' : '';
      const info = q.c.concat(q.a), tip = (info.length ? info.map(v => '• ' + v).join('\n') + '\n\n' : '') + (dnd ? 'Glisser vers un autre jour ou une autre demi-journée — cliquer pour ouvrir' : 'Cliquer pour ouvrir');
      return `<div onclick="EXSIM.editer('${x.e.id}')" ${dnd ? `draggable="true" ondragstart="event.dataTransfer.setData('text/plain','ep|${x.e.id}');event.dataTransfer.effectAllowed='move'"` : ''} title="${esc(tip)}" style="cursor:${dnd ? 'grab' : 'pointer'};margin-bottom:4px;padding:5px 7px;border-radius:8px;background:${c}1a;border-left:3px solid ${c};${cadre}font-size:12px;line-height:1.35">${q.c.length ? badge('!', '#dc2626', q.c) : q.a.length ? badge('!', '#f59e0b', q.a) : ''}<b>${esc(t[0])}</b><br>${t.slice(1).map(esc).join('<br>')}${info.length ? `<div style="margin-top:3px;font-size:10.5px;font-weight:700;color:${q.c.length ? '#b91c1c' : '#b45309'}">${q.c.length ? '⛔ ' + q.c.length + ' conflit(s)' : ''}${q.c.length && q.a.length ? ' · ' : ''}${q.a.length ? '⚠ ' + q.a.length + ' alerte(s)' : ''} — survoler ou cliquer</div>` : ''}</div>`; }).join('')}</td>`).join('')}</tr>`).join('')).join('');
  const bandeau = !an ? '' : nbC || nbA ? `<div class="flex gap-3 items-center flex-wrap mb-2 text-sm" style="font-weight:700"><span style="color:#b91c1c"><span style="display:inline-block;width:16px;height:16px;border-radius:50%;background:#dc2626;color:#fff;text-align:center;line-height:16px;font-size:11px">!</span> ${nbC} créneau(x) en conflit (bloquant)</span><span style="color:#b45309"><span style="display:inline-block;width:16px;height:16px;border-radius:50%;background:#f59e0b;color:#fff;text-align:center;line-height:16px;font-size:11px">!</span> ${nbA} créneau(x) avec alerte</span><span class="text-xs text-gray-500" style="font-weight:600">Survolez le point d’exclamation pour le détail, cliquez sur le créneau pour le corriger.</span></div>` : '<div class="text-sm mb-2" style="color:#047857;font-weight:700">✓ Aucun conflit ni alerte sur les créneaux.</div>';
  return `<div class="ex-card" style="overflow-x:auto">${bandeau}<table class="ex-tbl" style="min-width:${180 + n * 140}px"><thead><tr><th>${mode === 'cj' ? 'Classe' : 'Jour'}</th>${th}</tr></thead><tbody>${corps}</tbody></table>
    <p class="text-xs text-gray-400 mt-2">Matin = épreuve qui commence avant 12 h. Cliquez sur une épreuve pour l'ouvrir.${dnd ? ' ✋ Glissez une épreuve dans une autre case de sa classe (autre jour, matin ↔ après-midi) : l’emploi du temps est mis à jour aussitôt.' : ''}</p></div>`;
}
// Vue globale : glisser une épreuve vers un autre jour / une autre demi-journée (même classe) → emploi du temps mis à jour
function grDrop(ev, classe, jour, demi) {
  ev.preventDefault(); ev.currentTarget.style.background = '';
  if (lecture()) return;
  const d = String(ev.dataTransfer.getData('text/plain')); if (!d.startsWith('ep|')) return;
  const e = S().epreuves.find(x => x.id === d.slice(3)); if (!e) return;
  if (e.classe !== classe) { msg(`Impossible : « ${e.matiere || 'Épreuve'} » est une épreuve de ${e.classe}. Déposez-la sur une case de sa classe.`, false); return; }
  const a0 = h2m(e.debut), dur = h2m(e.fin) - a0, d0 = a0 < MIDI ? 0 : 1, pas = +S().pas || 15;
  if (jour === e.jour && demi === d0) return;
  let n0 = a0;
  if (demi !== d0) {   // matin ↔ après-midi : horaire proposé (décalage de 5 h), modifiable
    let prop = demi ? Math.max(a0 + 300, MIDI) : Math.max(h0(), Math.min(a0 - 300, MIDI - pas));
    prop = Math.round(Math.min(prop, h1() - dur) / pas) * pas;
    const v = prompt(`${e.classe} · ${e.matiere || 'Épreuve'} (${dur} min)\nHeure de début ${libJour(jour)} ${demi ? 'après-midi' : 'matin'} :`, m2h(prop));
    if (v == null) return;
    n0 = h2m(String(v).trim().replace(/h/i, ':').replace(/:$/, ':00'));
    if (isNaN(n0)) { msg('Heure invalide (format HH:MM).', false); return; }
    if ((n0 < MIDI ? 0 : 1) !== demi) { msg(demi ? 'L’après-midi commence à 12:00 : choisissez une heure à partir de 12:00.' : 'Le matin : choisissez une heure avant 12:00.', false); return; }
  }
  const D = JSON.parse(JSON.stringify(e)); D.jour = jour; D.debut = m2h(n0); D.fin = m2h(n0 + dur);
  const lib = `${e.classe} · ${e.matiere || 'Épreuve'} → ${libJour(jour)} ${D.debut}–${D.fin}`;
  if (!erreursEpreuve(D).length && !manquants(D).length) {
    S().epreuves[S().epreuves.findIndex(x => x.id === e.id)] = D;
    S().epreuves.sort((a, b) => a.jour - b.jour || h2m(a.debut) - h2m(b.debut));
    X.edtG = null; modifie(); rendreTabs(); garderScroll();
    const sur = D.salles.map(sa => ({ sa, st: etatSalle(sa.id, D) })).filter(x => x.st.depasse), cT = D.salles.reduce((t, sa) => t + capSalle(sa.id), 0), nT = effectif(D.classe);
    if (sur.length || (D.salles.length && cT < nT)) msg('Épreuve déplacée : ' + lib + ' — ⚠ ' + sur.map(x => `capacité dépassée en salle ${salle(x.sa.id).num} (${x.st.cap} places) : ${x.st.det} = ${x.st.total} étudiants, ${x.st.trop} de trop`).concat(D.salles.length && cT < nT ? [`${nT} étudiants pour ${cT} places`] : []).join(' ; '), false);
    else msg('Épreuve déplacée (emploi du temps mis à jour) : ' + lib);
  } else {   // salle ou surveillant indisponible : on ouvre l'épreuve dans l'emploi du temps pour ajuster puis valider
    X.draft = D; X.classeSel = D.classe; X.onglet = 'edt'; rendreTabs(); rendreCorps();
    msg('Déplacement à confirmer : la salle ou un surveillant n’est pas disponible sur ce créneau. Ajustez à droite puis validez.', false);
  }
}
const LIBG = { cj: 'Classes par jour (matin - après-midi)', jc: 'Jours par classe (matin - après-midi)' };
async function exportGrille(mode, format, audit) {
  if (estVueSurv(mode)) return exportSurv(mode, format);
  const G = grille(mode, audit ? (S().optim || X.prop) : null), n = G.cols.length, titre = LIBG[mode];
  if (!n) { msg('Rien à exporter.', false); return; }
  const tete = [mode === 'cj' ? 'Demi-journée' : 'Jour', mode === 'cj' ? 'Classe' : 'Demi-journée'].concat(G.cols);
  const lignes = []; G.groupes.forEach(g => g.lignes.forEach((l, i) => lignes.push({ g: g.titre, prem: i === 0, nb: g.lignes.length, l })));
  const val = L => L.map(x => x.txt).join('\n\n');
  try {
    if (format === 'xlsx') {
      msg('Préparation du fichier Excel…'); await libExcel();
      const aoa = [[`${S().titre || 'Simulation'} — ${titre}`], [`HECG · ${semaineTxt()} · exporté le ${new Date().toLocaleString('fr-FR')}`], [], tete];
      lignes.forEach(x => aoa.push([x.prem ? x.g : '', x.l.lab].concat(x.l.cells.map(val))));
      const ws = XS.utils.aoa_to_sheet(aoa), nc = n + 2, rows = [{ hpt: 30 }, { hpt: 18 }, { hpt: 6 }, { hpt: 24 }];
      const merges = [{ s: { r: 0, c: 0 }, e: { r: 0, c: nc - 1 } }, { s: { r: 1, c: 0 }, e: { r: 1, c: nc - 1 } }];
      let r0 = 4; G.groupes.forEach(g => { if (g.lignes.length > 1) merges.push({ s: { r: r0, c: 0 }, e: { r: r0 + g.lignes.length - 1, c: 0 } }); r0 += g.lignes.length; });
      for (let R = 0; R < aoa.length; R++) for (let c = 0; c < nc; c++) {
        const a = XS.utils.encode_cell({ r: R, c }); if (!ws[a]) ws[a] = { t: 's', v: '' };
        let st;
        if (R === 0) st = XST.T; else if (R === 1) st = XST.ST; else if (R === 2) st = {}; else if (R === 3) st = XST.H;
        else {
          const i = R - 4, x = lignes[i];
          st = JSON.parse(JSON.stringify(c === 0 ? XST.H : (i % 2 ? XST.D2 : XST.D1)));
          if (c === 0) st.alignment = { vertical: 'center', horizontal: 'center', wrapText: true };
          if (c === 1) { st.font = Object.assign({}, st.font, { bold: true }); if (x.l.coul) st.border = Object.assign({}, st.border, { left: { style: 'thick', color: { rgb: x.l.coul.slice(1).toUpperCase() } } }); }
        }
        ws[a].s = JSON.parse(JSON.stringify(st));
      }
      lignes.forEach(x => { const nl = Math.max(1, ...x.l.cells.map(L => val(L).split('\n').length)); rows.push({ hpt: 15 * nl + 6 }); });
      ws['!merges'] = merges; ws['!rows'] = rows; ws['!cols'] = [{ wch: 14 }, { wch: 18 }].concat(G.cols.map(() => ({ wch: 26 })));
      ws['!ref'] = XS.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: aoa.length - 1, c: nc - 1 } });
      const wb = XS.utils.book_new(); XS.utils.book_append_sheet(wb, ws, mode === 'cj' ? 'Classes x jours' : 'Jours x classes');
      XS.writeFile(wb, nomFichier(titre, 'xlsx')); msg('Fichier Excel téléchargé ✓');
    } else {
      // Toujours 2 pages : une pour le matin, une pour l'après-midi ; chaque tableau est réduit au cas par cas pour tenir sur sa page
      const { doc, lg } = await pdfNouveau(), Jp = window.jspdf.jsPDF, BAS = PH - 17;
      const pages = DEMI.map((d, k) => {
        if (mode === 'cj') { const grp = G.groupes.find(g => g.titre === d);
          return { titre: d, head: ['Classe'].concat(G.cols), lignes: grp ? grp.lignes.map(l => ({ lab: l.lab, coul: l.coul, cells: l.cells })) : [], colCoul: null }; }
        const L = G.groupes.map(g => ({ lab: g.titre, cells: g.lignes[k].cells }));
        const keep = G.cols.map((c, i) => L.some(l => l.cells[i].length)), cols = G.cols.filter((c, i) => keep[i]);   // classes sans épreuve sur la demi-journée masquées
        return { titre: d, head: ['Jour'].concat(cols), lignes: cols.length ? L.map(l => ({ lab: l.lab, cells: l.cells.filter((c, i) => keep[i]) })) : [], colCoul: G.colCoul.filter((c, i) => keep[i]) };
      });
      // texte compact pour le PDF : « Matière · 08:30 - 11:30 » puis le lieu, sans ligne vide entre deux épreuves
      const valC = L => L.map(x => { const t = x.txt.split('\n'); return t[0] + ' · ' + t[1] + (t.length > 2 ? '\n' + t.slice(2).join('\n') : ''); }).join('\n');
      const dessiner = (D, P, fs) => {
        const nb = P.lignes.reduce((t, l) => t + l.cells.reduce((u, L) => u + L.length, 0), 0);
        let y = pdfTitreSection(D, TOP + 4, { titre: P.titre + ' - ' + (mode === 'cj' ? 'classes par jour' : 'jours par classe'), sous: (P.titre === 'Matin' ? 'Épreuves qui commencent avant 12 h' : 'Épreuves qui commencent à partir de 12 h') + ' · ' + nb + ' épreuve(s)', coul: P.titre === 'Matin' ? '#F26522' : '#1A4E8A' });
        if (!P.lignes.length) { D.setFont('helvetica', 'italic'); D.setFontSize(10); D.setTextColor(148, 163, 184); D.text(pdfT('Aucune épreuve sur cette demi-journée.'), MX + 5, y + 4); return true; }
        const nc = P.head.length - 1, c0 = Math.max(22, Math.min(32, fs * 4)), cw = (PW - 2 * MX - c0) / nc;
        D.autoTable({ startY: y, head: [P.head.map(pdfT)], body: P.lignes.map(l => [pdfT(l.lab)].concat(l.cells.map(L => pdfT(valC(L))))), theme: 'grid',
          margin: { left: MX, right: MX, top: TOP, bottom: 17 }, rowPageBreak: 'avoid',
          styles: { font: 'helvetica', fontSize: fs, cellPadding: Math.max(0.5, fs * 0.2), lineColor: [221, 228, 238], lineWidth: 0.2, textColor: [14, 26, 43], valign: 'top', overflow: 'linebreak' },
          headStyles: { fillColor: [26, 78, 138], textColor: 255, fontStyle: 'bold', fontSize: Math.max(fs, 5.5) },
          columnStyles: Object.assign({ 0: { cellWidth: c0, fontStyle: 'bold' } }, ...Array.from({ length: nc }, (_, i) => ({ [i + 1]: { cellWidth: cw } }))),
          didDrawCell: d => { if (d.section === 'body' && d.column.index === 0) { const l = P.lignes[d.row.index]; if (l && l.coul) { D.setFillColor(...RGB(l.coul)); D.rect(d.cell.x, d.cell.y, 1.4, d.cell.height, 'F'); } }
            if (d.section === 'head' && d.column.index > 0 && P.colCoul && P.colCoul[d.column.index - 1]) { D.setFillColor(...RGB(P.colCoul[d.column.index - 1])); D.rect(d.cell.x, d.cell.y + d.cell.height - 1.2, d.cell.width, 1.2, 'F'); } } });
        return D.getNumberOfPages() === 1 && D.lastAutoTable.finalY <= BAS;
      };
      let serre = false;
      pages.forEach((P, i) => {
        // taille de police la plus grande qui fait tenir le tableau sur une seule page (essais sur un document brouillon)
        let fs = 3.2; for (let f = 11; f >= 3.2; f -= 0.2) { const T = new Jp({ orientation: 'landscape', unit: 'mm', format: 'a4' }); if (dessiner(T, P, f)) { fs = f; break; } if (f - 0.2 < 3.2) serre = true; }
        if (i) doc.addPage();
        const p0 = doc.getNumberOfPages(); dessiner(doc, P, fs);
        while (doc.getNumberOfPages() > p0) doc.deletePage(doc.getNumberOfPages());   // garde-fou : jamais plus d'une page par demi-journée
      });
      if (serre) msg('Tableau très chargé : police réduite au minimum, certaines cellules peuvent être coupées.', false);
      pdfHabiller(doc, lg, titre); doc.save(nomFichier(titre, 'pdf')); if (!serre) msg('PDF téléchargé ✓ — 2 pages : matin / après-midi');
    }
  } catch (e) { msg('Export impossible : ' + e.message, false); }
}
/* ---------- surveillants × jours / semaine × surveillants + personnes en backup ----------
   s.backup = [{ id, nom, source, jour, demi }] : personnes mobilisables en cas d'absence (surveillant de la simulation,
   personnel, formateur ou personne extérieure). Modifiable même semaine terminée ; n'entre pas dans les contrôles de surveillance. */
const estVueSurv = k => k === 'sj' || k === 'js';
const zoneDemi = d => (d ? [Math.max(MIDI, h0()), h1()] : [h0(), Math.min(MIDI, h1())]);
const backups = () => (S().backup || []).filter(b => b.jour < S().nbJours);
const backupsDe = (jour, demi) => backups().filter(b => b.jour === jour && b.demi === demi).sort((a, b) => nomTri(a.nom).localeCompare(nomTri(b.nom), 'fr'));
const rowsVue = () => affectations(S().optim ? X.etatVersion : 'init');
// Créneaux d'un surveillant (relais compris) ; deux classes surveillées ensemble dans la même salle = un seul créneau
function creneauxSurv(sid, R) {
  const v = surv(sid), out = [];
  R.filter(r => r.surv.includes(sid)).forEach(r => {
    const w = fenR(r, sid), d = out.find(x => x.jour === r.jour && x.salleId === r.salleId && x.a0 === w[0] && x.a1 === w[1]);
    if (d) d.parts = d.parts.concat(r.parts); else out.push({ sid, jour: r.jour, a0: w[0], a1: w[1], salleId: r.salleId, parts: r.parts.slice(), relais: !!(r.cren && r.cren[sid]), avec: r.surv.filter(x => x !== sid) });
  });
  out.forEach(c => { const o = out.find(x => x !== c && x.jour === c.jour && x.salleId !== c.salleId && ov(c.a0, c.a1, x.a0, x.a1));
    c.pb = o ? 'Déjà en salle ' + salle(o.salleId).num + ' de ' + m2h(o.a0) + ' à ' + m2h(o.a1) : v && missionDe(v, c.jour, c.a0, c.a1) ? 'En mission : ' + missionDe(v, c.jour, c.a0, c.a1) : v && !dispoOk(v, c.jour, c.a0, c.a1) ? 'Hors de ses disponibilités (' + dispoTexte(v, c.jour) + ')' : ''; });
  return out.sort((a, b) => a.jour - b.jour || a.a0 - b.a0);
}
function dureeSurv(L) { // minutes réellement surveillées (créneaux superposés comptés une fois)
  let t = 0; [...new Set(L.map(c => c.jour))].forEach(j => { let fin = -1; L.filter(c => c.jour === j).sort((a, b) => a.a0 - b.a0).forEach(c => { t += Math.max(0, c.a1 - Math.max(c.a0, fin)); fin = Math.max(fin, c.a1); }); });
  return t;
}
const demiC = c => (c.a0 < MIDI ? 0 : 1);
const partsC = c => [...new Set(c.parts.map(p => p.classe + ' · ' + (p.matiere || 'Épreuve')))].join(' + ');
const heureC = c => m2h(c.a0) + ' – ' + m2h(c.a1) + (c.relais ? ' (relais)' : '');
// Une personne en backup est-elle vraiment mobilisable sur cette demi-journée ?
function etatBackup(id, jour, demi, R) {
  const z = zoneDemi(demi), v = surv(id); if (!(z[1] > z[0])) return { ok: false, txt: 'hors plage horaire' };
  let L = [z]; const pl = v && v.dispo && v.dispo[String(jour)];
  if (pl) L = interZ(L, pl.map(p => [h2m(p[0]), h2m(p[1])]));
  if (!L.length) return { ok: false, txt: 'indisponible' };
  const oc = rolesDe(id, jour, demi).find(q => defRole(q).occ); if (oc) return { ok: false, txt: oc };
  R.filter(r => r.jour === jour && r.surv.includes(id)).forEach(r => { L = moinsZ(L, fenR(r, id)); });
  L = L.filter(x => x[1] - x[0] >= 5);
  if (!L.length) return { ok: false, txt: 'déjà en surveillance' };
  return L.length === 1 && L[0][0] === z[0] && L[0][1] === z[1] ? { ok: true, txt: '' } : { ok: true, partiel: true, txt: 'libre ' + libZ(L) };
}
function personnesSurv() { // surveillants de la simulation, puis personnes uniquement en backup
  const L = S().surveillants.map(v => ({ id: v.id, nom: v.nom }));
  backups().forEach(b => { if (!L.some(x => x.id === b.id)) L.push({ id: b.id, nom: b.nom, seul: true }); });
  rolesAutres().forEach(b => { if (!L.some(x => x.id === b.id)) L.push({ id: b.id, nom: b.nom, seul: true }); });
  return L;
}
function donneesSurv() {
  const R = rowsVue(), P = personnesSurv().map(p => Object.assign(p, { L: creneauxSurv(p.id, R), bk: backups().filter(b => b.id === p.id), ro: rolesAutres().filter(r => r.id === p.id) }));
  if (X.svFiltre && !P.some(p => p.id === X.svFiltre)) X.svFiltre = '';
  return { R, P, J: Array.from({ length: S().nbJours }, (_, j) => j) };
}
/* ----- couleur par surveillant : s.coulSurv = { idSurv: '#rrggbb' }, valable toute la semaine et dans les exports ----- */
const PALETTE_SURV = COUL.concat(['#65a30d', '#c026d3', '#0284c7', '#e11d48', '#7c3aed', '#ca8a04', '#0d9488', '#475569']);
const coulS = id => { const c = S().coulSurv && S().coulSurv[id]; return /^#[0-9a-f]{6}$/i.test(c || '') ? c : ''; };
const teinte = c => '#' + RGB(c).map(x => Math.round(x * 0.18 + 255 * 0.82).toString(16).padStart(2, '0')).join('');   // fond clair pour les exports
function svCoul(id, v) { if (!X.ecriture) return; const m = S().coulSurv = S().coulSurv || {}; if (v) m[id] = v; else delete m[id]; modifie(); garderScroll(); }
function svCoulAuto() { // une couleur différente à chaque personne qui n'en a pas encore
  if (!X.ecriture) return; const m = S().coulSurv = S().coulSurv || {}, P = personnesSurv(); let n = 0;
  P.filter(p => !coulS(p.id)).forEach(p => { const pris = P.map(x => coulS(x.id)); m[p.id] = PALETTE_SURV.find(c => !pris.includes(c)) || PALETTE_SURV[n % PALETTE_SURV.length]; n++; });
  if (n) { modifie(); msg('Couleurs attribuées — pensez à enregistrer'); } garderScroll();
}
function svCoulVider() { if (!X.ecriture || !confirm('Retirer toutes les couleurs des surveillants ?')) return; S().coulSurv = {}; modifie(); garderScroll(); }
/* reprise des couleurs d'une autre simulation : seulement les personnes présentes ici, reconnues par leur fiche puis par leur nom */
async function svCoulListe() {
  if (!X.ecriture) return; const sim = X.S; msg('Chargement des simulations…');
  try { const r = await lire({ op: 'liste' }); if (X.S !== sim) return; if (!r.success) { msg(r.message, false); return; }
    const L = (r.data || []).filter(s => String(s.id) !== String(X.id)); if (!L.length) { msg('Aucune autre simulation enregistrée.', false); return; }
    X.coulSims = { sim, L }; const b = $('exMsg'); if (b) b.remove(); garderScroll(); } catch (e) { msg(e.message, false); }
}
async function svCoulReprendre(id) {
  if (!X.ecriture || !id) return; const sim = X.S; msg('Reprise des couleurs…');
  try {
    const r = await lire({ op: 'get', id }); if (X.S !== sim) return; if (!r.success) { msg(r.message, false); return; }
    const o = r.sim || {}, C = o.coulSurv || {}, bon = c => /^#[0-9a-f]{6}$/i.test(c || ''), cle = n => norm(n).split(/[^A-Z0-9]+/).filter(Boolean).sort().join(' '), parNom = {};
    [].concat(o.surveillants || [], o.backup || [], o.roles || []).forEach(p => { const k = cle(p.nom); if (k && bon(C[p.id]) && !parNom[k]) parNom[k] = C[p.id]; });
    if (!Object.values(C).some(bon)) { msg('Cette simulation n\'a pas de couleurs de surveillants.', false); return; }
    const m = Object.assign({}, S().coulSurv), P = personnesSurv(), sans = []; let n = 0;
    P.forEach(p => { const c = bon(C[p.id]) ? C[p.id] : parNom[cle(p.nom)]; if (c) { m[p.id] = c; n++; } else sans.push(p); });
    if (!n) { msg('Aucun surveillant en commun avec une couleur dans cette simulation.', false); return; }
    S().coulSurv = m; X.coulSims = null; modifie(); garderScroll();
    msg(`${n} couleur(s) reprise(s) ✓${sans.length ? ' — absents de l\'autre simulation ou sans couleur : ' + sans.map(p => p.nom).join(', ') : ''} — pensez à enregistrer`);
  } catch (e) { msg(e.message, false); }
}
function vCouleurs() {
  const P = personnesSurv(), L = X.ecriture ? P : P.filter(p => coulS(p.id)); if (!L.length) return '';
  return `<div class="ex-card" style="padding:14px 18px;margin-bottom:14px"><div class="flex gap-2 flex-wrap items-center"><span class="text-xs font-black uppercase text-gray-400">🎨 Couleurs</span>${L.map(p => { const c = coulS(p.id);
      return `<span class="ex-chip" style="margin:0;${c ? `background:${c}26;box-shadow:inset 0 0 0 1px ${c}` : ''}">${X.ecriture ? `<input type="color" list="exPalSurv" value="${c || '#cbd5e1'}" title="Choisir la couleur de ${esc(p.nom)}" onchange="EXSIM.svCoul('${esc(p.id)}',this.value)" style="width:22px;height:22px;padding:0;border:0;background:none;cursor:pointer">` : `<span class="ex-dot" style="background:${c}"></span>`}${esc(p.nom)}${c && X.ecriture ? `<button title="Retirer la couleur" onclick="EXSIM.svCoul('${esc(p.id)}','')">×</button>` : ''}</span>`; }).join('')}
      ${X.ecriture ? `<button class="ex-b sm" onclick="EXSIM.svCoulAuto()">Attribuer automatiquement</button>${X.coulSims && X.coulSims.sim === X.S ? `<select class="ex-in" style="width:auto;max-width:320px" aria-label="Simulation dont reprendre les couleurs" onchange="EXSIM.svCoulReprendre(this.value)"><option value="">Reprendre les couleurs de…</option>${X.coulSims.L.map(s => `<option value="${esc(s.id)}">${esc(s.titre || 'Sans titre')}${s.lundi ? ' — semaine du ' + esc(new Date(s.lundi + 'T12:00:00').toLocaleDateString('fr-FR')) : ''}</option>`).join('')}</select>` : '<button class="ex-b sm" title="Reprendre les couleurs des surveillants communs aux deux simulations" onclick="EXSIM.svCoulListe()">🎨 Reprendre d\'une autre simulation</button>'}${Object.keys(S().coulSurv || {}).length ? '<button class="ex-b sm" onclick="EXSIM.svCoulVider()">Tout retirer</button>' : ''}<datalist id="exPalSurv">${PALETTE_SURV.map(c => `<option value="${c}">`).join('')}</datalist>` : ''}</div></div>`;
}
// Créneaux d'une demi-journée regroupés par surveillant (dans l'ordre de leur première surveillance), puis par heure
function parSurv(L) {
  const G = []; L.slice().sort((a, b) => a.a0 - b.a0).forEach(c => { let g = G.find(x => x.sid === c.sid); if (!g) G.push(g = { sid: c.sid, nom: c.nom, L: [] }); g.L.push(c); });
  return G.sort((a, b) => a.L[0].a0 - b.L[0].a0 || nomTri(a.nom).localeCompare(nomTri(b.nom), 'fr'));
}
function carteC(c) {
  const k = coulS(c.sid) || couleur(c.parts[0].classe);
  return `<div onclick="EXSIM.editer('${esc(c.parts[0].epId)}')" title="${esc((c.pb ? '⛔ ' + c.pb + '\n' : '') + 'Cliquer pour ouvrir l’épreuve')}" style="cursor:pointer;margin-bottom:4px;padding:5px 7px;border-radius:8px;background:${k}1a;border-left:3px solid ${k};${c.pb ? 'outline:2px solid #dc2626;' : ''}font-size:12px;line-height:1.35"><b>${esc(heureC(c))}</b> · Salle ${esc(salle(c.salleId).num)}<br>${esc(partsC(c))}${c.avec.length ? `<br><span style="opacity:.7">avec ${esc(nomsSurv(c.avec))}</span>` : ''}${c.pb ? `<div style="font-size:10.5px;font-weight:700;color:#b91c1c">⛔ ${esc(c.pb)}</div>` : ''}</div>`;
}
const puceBk = (txt, t, c) => `<span style="${c ? `box-shadow:inset 4px 0 0 ${c};padding-left:11px !important;` : ''}display:inline-block;margin:0 4px 4px 0;padding:3px 8px;border-radius:8px;font-size:11.5px;font-weight:700;background:${t.ok ? '#ecfeff' : '#fee2e2'};color:${t.ok ? '#0e7490' : '#b91c1c'}">🛟 ${esc(txt)}${t.txt ? ` <span style="font-weight:600">(${esc(t.txt)})</span>` : ''}</span>`;
const puceRole = (role, nom) => `<span style="display:inline-block;margin:0 4px 4px 0;padding:3px 8px;border-radius:8px;font-size:11.5px;font-weight:700;background:${coulRole(role)}1a;color:${coulRole(role)}">${icoRole(role)} ${nom ? esc(nom) + ' <span style="font-weight:600">· ' + esc(role) + '</span>' : esc(role)}</span>`;
const rolesDemi = (j, k) => rolesAutres().filter(r => r.jour === j && r.demi === k).sort((a, b) => a.role.localeCompare(b.role, 'fr') || nomTri(a.nom).localeCompare(nomTri(b.nom), 'fr'));
function vSurvJours() { // un emploi du temps à la semaine par surveillant
  const { R, P, J } = donneesSurv(), choisis = P.filter(p => !X.svFiltre || p.id === X.svFiltre);
  if (!P.length) return '<div class="ex-card">Aucun surveillant : ajoutez-en dans l’onglet Surveillants.</div>';
  const actifs = choisis.filter(p => X.svFiltre || p.L.length || p.bk.length || p.ro.length), libresS = choisis.filter(p => !actifs.includes(p));
  const corps = actifs.map(p => { const v = surv(p.id);
    return `<tr><td colspan="${J.length + 1}" style="background:#1A4E8A;color:#fff;font-weight:800;font-size:13px;padding:8px 12px;${coulS(p.id) ? `border-left:10px solid ${coulS(p.id)}` : ''}">👁 ${esc(p.nom)} <span style="font-weight:600;opacity:.85">— ${H1(dureeSurv(p.L))} de surveillance · ${p.L.length} créneau(x)${p.bk.length ? ' · ' + p.bk.length + ' demi-journée(s) en backup' : ''}${p.seul ? ' · backup uniquement' : ''}</span></td></tr>` +
      DEMI.map((d, k) => `<tr><td style="font-weight:800;white-space:nowrap;border-left:4px solid #F26522">${d}</td>${J.map(j => {
        const L = p.L.filter(c => c.jour === j && demiC(c) === k), b = p.bk.some(x => x.jour === j && x.demi === k), pl = v && v.dispo && v.dispo[String(j)];
        const abs = !!pl && !interZ([zoneDemi(k)], pl.map(x => [h2m(x[0]), h2m(x[1])])).length;
        return `<td style="vertical-align:top">${L.map(c => carteC(c)).join('')}${b ? puceBk('Backup', etatBackup(p.id, j, k, R), coulS(p.id)) : ''}${rolesDe(p.id, j, k).map(r => puceRole(r)).join('')}${!L.length && !b && !rolesDe(p.id, j, k).length ? `<span style="font-size:11.5px;color:#94a3b8">${abs ? 'indisponible' : '—'}</span>` : ''}</td>`; }).join('')}</tr>`).join(''); }).join('');
  return `<div class="ex-card" style="overflow-x:auto">${corps ? `<table class="ex-tbl" style="min-width:${130 + J.length * 150}px"><thead><tr><th></th>${J.map(j => `<th style="min-width:140px;width:${Math.floor(90 / J.length)}%">${esc(libJour(j))}</th>`).join('')}</tr></thead><tbody>${corps}</tbody></table>` : '<p class="text-sm text-gray-400">Aucune surveillance affectée pour l’instant.</p>'}
    ${libresS.length ? `<p class="text-xs text-gray-500 mt-2"><b>Sans surveillance cette semaine :</b> ${libresS.map(p => esc(p.nom)).join(', ')}</p>` : ''}</div>`;
}
function vSemaineSurv() { // la semaine en colonnes : qui surveille, jour par jour
  const { R, P, J } = donneesSurv(), C = [].concat(...P.map(p => p.L.map(c => Object.assign({ nom: p.nom }, c))));
  const vides = R.filter(r => !r.surv.length);
  const ligne = k => `<tr><td style="font-weight:800;white-space:nowrap;border-left:4px solid #F26522">${DEMI[k]}</td>${J.map(j => { const L = C.filter(c => c.jour === j && demiC(c) === k), V = vides.filter(r => r.jour === j && demiC(r) === k);
      return `<td style="vertical-align:top">${parSurv(L).map(g => { const c = coulS(g.sid); return `<div style="margin-bottom:8px;padding:6px 6px 2px;border-radius:10px;border:1px solid ${c || '#e2e8f0'};${c ? `background:${c}14` : ''}"><div style="font-size:12.5px;font-weight:800;margin:0 2px 5px">${c ? `<span class="ex-dot" style="display:inline-block;background:${c}"></span> ` : ''}${esc(g.nom)}${g.L.length > 1 ? ` <span style="font-weight:600;color:#64748b;font-size:11px">${g.L.length} surveillances</span>` : ''}</div>${g.L.map(x => carteC(x)).join('')}</div>`; }).join('')}${V.map(r => `<div style="margin-bottom:4px;padding:5px 7px;border-radius:8px;background:#fffbeb;border-left:3px solid #f59e0b;font-size:12px;line-height:1.35;color:#b45309"><b>⚠ Sans surveillant</b><br>${m2h(r.a0)} – ${m2h(r.a1)} · Salle ${esc(salle(r.salleId).num)}</div>`).join('')}${L.length || V.length ? '' : '<span style="color:#94a3b8">—</span>'}</td>`; }).join('')}</tr>
    <tr style="background:#f0fdff"><td style="font-weight:800;white-space:nowrap;border-left:4px solid #0891b2;color:#0e7490">🛟 Backup</td>${J.map(j => `<td style="vertical-align:top">${backupsDe(j, k).map(b => puceBk(b.nom, etatBackup(b.id, j, k, R), coulS(b.id))).join('') || '<span style="color:#94a3b8">—</span>'}</td>`).join('')}</tr>${J.some(j => rolesDemi(j, k).length) ? `
    <tr style="background:#faf8ff"><td style="font-weight:800;white-space:nowrap;border-left:4px solid #7c3aed;color:#6d28d9">🏷️ Missions annexes</td>${J.map(j => `<td style="vertical-align:top">${rolesDemi(j, k).map(r => puceRole(r.role, r.nom)).join('') || '<span style="color:#94a3b8">—</span>'}</td>`).join('')}</tr>` : ''}`;
  return `<div class="ex-card" style="overflow-x:auto"><table class="ex-tbl" style="min-width:${130 + J.length * 170}px"><thead><tr><th></th>${J.map(j => { const n = new Set(C.filter(c => c.jour === j).map(c => c.sid)).size; return `<th style="min-width:160px;width:${Math.floor(90 / J.length)}%">${esc(libJour(j))}<br><span style="font-weight:600;text-transform:none;letter-spacing:0">${n} surveillant(s)</span></th>`; }).join('')}</tr></thead><tbody>${ligne(0)}${ligne(1)}</tbody></table>
    <p class="text-xs text-gray-400 mt-2">Matin = surveillance qui commence avant 12 h. Cliquez sur un créneau pour ouvrir l’épreuve.</p></div>`;
}
/* ----- désignation des personnes en backup ----- */
const bkRole = () => (rolesCat().some(x => x.nom === X.bkRole) ? X.bkRole : 'Backup');
function vBackup() {
  const J = Array.from({ length: S().nbJours }, (_, j) => j), R = rowsVue(), nb = backups().length, nr = rolesAutres().length, ouvert = X.bkOuv == null ? estVueSurv(X.gVue) : X.bkOuv, CAT = rolesCat(), ro = bkRole(), estBk = ro === 'Backup';
  const noms = new Set(), opts = S().surveillants.map(v => [v.nom, 'Surveillant de la simulation']).concat((X.ref && X.ref.personnes || []).map(p => [p.nom, p.source])).filter(o => { const k = norm(o[0]); if (noms.has(k)) return false; noms.add(k); return true; });
  const vj = X.bkJ == null ? '' : String(X.bkJ), vd = X.bkD == null ? '' : String(X.bkD);
  X._rr = [];
  const puce = (nom, role, id, j, k) => { const t = etatRole(id, role, j, k, R), c = coulRole(role), i = X._rr.push({ id, role, j, k }) - 1;
    return `<span class="ex-chip ${t.ok ? '' : 'bad'}" style="${t.ok ? `background:${c}1a;color:${c}` : ''}">${icoRole(role)} ${esc(nom)} <span style="font-weight:600">${role === 'Backup' ? '' : '· ' + esc(role)}${t.txt && t.txt !== role ? ' (' + esc(t.txt) + ')' : ''}</span>${X.ecriture ? `<button title="Retirer" onclick="EXSIM.roleOter(${i})">×</button>` : ''}</span>`; };
  const cellule = (j, k) => { const B = backupsDe(j, k), O = rolesDemi(j, k);
    const L = S().surveillants.filter(v => !aRole(v.id, ro, j, k)).map(v => ({ v, t: etatRole(v.id, ro, j, k, R) })).sort((a, b) => (a.t.ok ? a.t.txt ? 1 : 0 : 2) - (b.t.ok ? b.t.txt ? 1 : 0 : 2) || nomTri(a.v.nom).localeCompare(nomTri(b.v.nom), 'fr'));
    return `<td style="vertical-align:top">${B.map(b => puce(b.nom, 'Backup', b.id, j, k)).join('') + O.map(b => puce(b.nom, b.role, b.id, j, k)).join('') || (X.ecriture ? '' : '—')}
      ${X.ecriture ? `<select style="height:28px;font-size:12px;width:100%;max-width:200px" onchange="if(this.value)EXSIM.bkAdd(this.value,${j},${k})"><option value="">+ ${esc(ro)}…</option>${L.map(({ v, t }) => `<option value="${esc(v.id)}" ${t.ok ? '' : 'disabled'}>${esc(v.nom)}${t.txt ? ' — ' + esc(t.txt) : ''}</option>`).join('')}</select>` : ''}</td>`; };
  return `<details class="ex-card" ${ouvert ? 'open' : ''}><summary onclick="EXSIM._bkOuv(!this.parentNode.open)" style="cursor:pointer;font-weight:800;color:#0e7490">🛟 Backup et missions annexes (${nb} backup · ${nr} mission(s))</summary>
    ${X.ecriture ? `<div class="ex-q">1. Choisissez la mission <span>— Salon de l’étudiant, accueil… ou backup</span></div><div class="flex gap-2 flex-wrap items-center">${CAT.map((r, i) => { const c = coulRole(r.nom), on = r.nom === ro; return `<button class="ex-b sm" title="${esc(r.desc || '')}" style="border-color:${c};${on ? `background:${c};color:#fff` : `color:${c}`}" onclick="EXSIM.bkRoleSet(${i})">${esc(r.ico || '🏷️')} ${esc(r.nom)}</button>`; }).join('')}<button class="ex-b sm" onclick="EXSIM._rdOuv(true,1)">+ Nouvelle mission</button></div>${vRolesDef()}
    <div class="ex-q">2. Choisissez la personne et le jour <span>— ou une case du tableau ci-dessous</span></div>
    <div class="flex gap-2 flex-wrap items-center mb-3"><input type="text" id="exBkNom" list="exBkList" placeholder="Surveillant, personnel, formateur ou autre personne…" style="width:320px;max-width:100%" onkeydown="if(event.key==='Enter')EXSIM.bkAjout()"><datalist id="exBkList">${opts.map(o => `<option value="${esc(o[0])}">${esc(o[1])}</option>`).join('')}</datalist>
      <select id="exBkJ" style="width:auto" onchange="EXSIM._bkQuand('bkJ',this.value)"><option value="">Choisir le jour…</option>${J.map(j => `<option value="${j}" ${vj === String(j) ? 'selected' : ''}>${esc(libJour(j))}</option>`).join('')}<option value="S" ${vj === 'S' ? 'selected' : ''}>Toute la semaine</option></select>
      <select id="exBkD" style="width:auto" onchange="EXSIM._bkQuand('bkD',this.value)"><option value="">Journée entière</option><option value="0" ${vd === '0' ? 'selected' : ''}>Matin</option><option value="1" ${vd === '1' ? 'selected' : ''}>Après-midi</option></select>
      <button class="ex-b pri" onclick="EXSIM.bkAjout()">+ Affecter : ${esc(ro)}</button></div>` : ''}
    <div style="overflow-x:auto"><table class="ex-tbl" style="min-width:${110 + J.length * 150}px"><thead><tr><th></th>${J.map(j => `<th>${esc(libJour(j))}</th>`).join('')}</tr></thead><tbody>${DEMI.map((d, k) => `<tr><td style="font-weight:800;white-space:nowrap">${d}</td>${J.map(j => cellule(j, k)).join('')}</tr>`).join('')}</tbody></table></div></details>`;
}
function roleOter(i) { const q = (X._rr || [])[i]; if (!q || !X.ecriture) return; if (q.role === 'Backup') { bkDel(q.id, q.j, q.k); return; } if (rolePoser(q.id, q.role, q.j, q.k, false)) modifie(); garderScroll(); }
function bkPose(p, jour, demi) {
  const B = S().backup = S().backup || []; if (B.some(b => b.id === p.id && b.jour === jour && b.demi === demi)) return false;
  B.push({ id: p.id, nom: p.nom, source: p.source || '', jour, demi }); return true;
}
function bkAdd(id, jour, demi) { const v = surv(id), ro = bkRole(); if (!X.ecriture || !v) return; if (rolePoser(id, ro, jour, demi, true)) { modifie(); msg(`${v.nom} : ${ro}, ${libJour(jour)} ${demi ? 'après-midi' : 'matin'} — pensez à enregistrer`); } garderScroll(); }
function bkDel(id, jour, demi) { if (!X.ecriture) return; S().backup = (S().backup || []).filter(b => !(b.id === id && b.jour === jour && b.demi === demi)); modifie(); garderScroll(); }
function bkAjout() {
  if (!X.ecriture) return;
  const nom = String($('exBkNom').value || '').trim(), vj = $('exBkJ').value, vd = $('exBkD').value, ro = bkRole(); if (!nom) { msg('Indiquez le nom de la personne.', false); return; }
  if (vj === '') { msg('Choisissez le jour.', false); return; }
  const meme = x => norm(x.nom) === norm(nom);
  const p = S().surveillants.find(meme) || (X.ref.personnes || []).find(meme) || (S().backup || []).concat(S().roles || []).find(meme) || { id: 'X-' + norm(nom).replace(/[^A-Z0-9]+/g, '-'), nom, source: 'Ajout libre' };
  const J = vj === 'S' ? Array.from({ length: S().nbJours }, (_, j) => j) : [+vj], D = vd === '' ? [0, 1] : [+vd], R = rowsVue(), non = []; let n = 0;
  J.forEach(j => D.forEach(d => { if (aRole(p.id, ro, j, d)) return; const t = etatRole(p.id, ro, j, d, R); if (!t.ok) { non.push(`${libJour(j)} ${DEMI[d].toLowerCase()} (${t.txt})`); return; }
    if (ro === 'Backup' ? bkPose(p, j, d) : rolePoser(p.id, ro, j, d, true, p)) n++; }));
  if (n) modifie(); garderScroll();
  if (non.length) msg(`${p.nom} — ${ro} : ${n} demi-journée(s) ajoutée(s). Non retenu : ${non.join(', ')}.`, false);
  else msg(n ? `${p.nom} — ${ro} : ${vj === 'S' ? 'toute la semaine' : libJour(+vj)}${vd === '' ? '' : ' ' + DEMI[+vd].toLowerCase()} — pensez à enregistrer` : `${p.nom} a déjà ce rôle à ce moment-là.`);
}
/* ----- exports des deux vues surveillants ----- */
const txtBk = (nom, t) => nom + (t.txt ? ' (' + t.txt + ')' : '');
function blocsSurvJours() {
  const { R, P, J } = donneesSurv();
  return P.filter(p => X.svFiltre ? p.id === X.svFiltre : p.L.length || p.bk.length || p.ro.length).map(p => ({ titre: p.nom, sous: `${H1(dureeSurv(p.L))} de surveillance · ${p.L.length} créneau(x)${p.bk.length ? ' · ' + p.bk.length + ' demi-journée(s) en backup' : ''}`,
    cols: [''].concat(J.map(libJour)), couleurs: ['#F26522', '#1A4E8A'], coul: coulS(p.id) || undefined,
    fonds: DEMI.map((d, k) => [''].concat(J.map(j => coulS(p.id) && (p.L.some(c => c.jour === j && demiC(c) === k) || p.bk.some(b => b.jour === j && b.demi === k) || rolesDe(p.id, j, k).length) ? teinte(coulS(p.id)) : ''))),
    rows: DEMI.map((d, k) => [d].concat(J.map(j => p.L.filter(c => c.jour === j && demiC(c) === k).map(c => `${heureC(c)}\nSalle ${salle(c.salleId).num}\n${partsC(c)}`)
      .concat(p.bk.some(b => b.jour === j && b.demi === k) ? [txtBk('BACKUP', etatBackup(p.id, j, k, R))] : []).concat(rolesDe(p.id, j, k).map(r => r.toUpperCase())).join('\n\n')))) }));
}
function blocsSemaineSurv() {
  const { R, P, J } = donneesSurv(), C = [].concat(...P.map(p => p.L.map(c => Object.assign({ nom: p.nom }, c))));
  return DEMI.map((d, k) => {
    const gr = J.map(j => parSurv(C.filter(c => c.jour === j && demiC(c) === k)));
    const col = J.map((j, i) => gr[i].map(g => g.nom + g.L.map(c => `\n${heureC(c)} · Salle ${salle(c.salleId).num}\n${partsC(c)}`).join(''))
      .concat(R.filter(r => !r.surv.length && r.jour === j && demiC(r) === k).map(r => `SANS SURVEILLANT\n${m2h(r.a0)} – ${m2h(r.a1)} · Salle ${salle(r.salleId).num}`)));
    const n = Math.max(0, ...col.map(L => L.length)), rows = Array.from({ length: n }, (_, i) => [i ? '' : 'Surveillance'].concat(col.map(L => L[i] || '')));
    const bk = J.map(j => backupsDe(j, k).map(b => txtBk(b.nom, etatBackup(b.id, j, k, R))).join('\n')); if (bk.some(Boolean)) rows.push(['Backup'].concat(bk));
    const ro = J.map(j => rolesDemi(j, k).map(r => r.nom + ' (' + r.role + ')').join('\n')); if (ro.some(Boolean)) rows.push(['Missions annexes'].concat(ro));
    return { titre: d + ' - surveillants par jour', sous: k ? 'Surveillances qui commencent à partir de 12 h' : 'Surveillances qui commencent avant 12 h', coul: k ? '#1A4E8A' : '#F26522', cols: [''].concat(J.map(libJour)), rows,
      fonds: Array.from({ length: n }, (_, i) => [''].concat(gr.map(G => (G[i] && coulS(G[i].sid) ? teinte(coulS(G[i].sid)) : '')))),
      couleurs: rows.map(r => (r[0] === 'Backup' ? '#0891b2' : r[0] === 'Missions annexes' ? '#7c3aed' : '#F26522')), vide: 'Aucune surveillance sur cette demi-journée.' };
  });
}
/* ----- PDF des surveillants : cartes aux couleurs de l'écran, police du CRM (fonts/) ----- */
let _polices = null;
async function pdfPolice(doc) { // renvoie le nom de la police ; Helvetica si le fichier est introuvable
  try {
    if (!_polices) _polices = await Promise.all(['Medium', 'ExtraBold'].map(async n => {
      const rep = await fetch('fonts/PlusJakartaSans-' + n + '.ttf'); if (!rep.ok) throw new Error('police ' + rep.status);
      const o = new Uint8Array(await rep.arrayBuffer()); let b = ''; for (let k = 0; k < o.length; k += 8192) b += String.fromCharCode.apply(null, o.subarray(k, k + 8192)); return btoa(b); }));
    ['normal', 'bold'].forEach((st, k) => { doc.addFileToVFS('PJS-' + st + '.ttf', _polices[k]); doc.addFont('PJS-' + st + '.ttf', 'PJS', st); });
    return 'PJS';
  } catch (e) { console.error(e); _polices = null; return 'helvetica'; }
}
const melange = (c, p) => RGB(c).map(x => Math.round(x * p + 255 * (1 - p)));          // couleur éclaircie
const nb = (n, u, us) => n + ' ' + (n > 1 ? us || u + 's' : u);
const fonce = c => { const L = RGB(c), l = (0.3 * L[0] + 0.59 * L[1] + 0.11 * L[2]) / 255, k = l > 0.45 ? 0.45 / l : 1; return L.map(x => Math.round(x * k)); };   // lisible sur fond clair
async function pdfSurv(mode, titre) {
  const { doc, lg } = await pdfNouveau(), F = await pdfPolice(doc), { R, P, J } = donneesSurv();
  const tx = v => F === 'PJS' ? String(v == null ? '' : v).replace(/[^\u0020-\u024F\u2013\u2014\u2018\u2019\u201c\u201d\u2022\u2026\u20ac]/g, '').trim() : pdfT(v);
  const LAB = 25, GAP = 2, cw = (PW - 2 * MX - LAB - GAP * J.length) / J.length, BAS = PH - 16, xj = i => MX + LAB + GAP + i * (cw + GAP);
  const NOIR = [15, 23, 42], GRIS = [100, 116, 139];
  // Texte avec retour à la ligne ; renvoie la hauteur occupée (dess = false : mesure seulement)
  const ecrire = (v, x, y, w, t, gras, coul, dess) => {
    doc.setFont(F, gras ? 'bold' : 'normal'); doc.setFontSize(t); const L = doc.splitTextToSize(tx(v), w), h = t * 0.3528 * 1.28;
    if (dess) { doc.setTextColor(...coul); L.forEach((l, k) => doc.text(l, x, y + h * k + t * 0.3528 * 0.98)); }
    return L.length * h; };
  const creneau = (c, x, y, w, z, dess) => { // un créneau de surveillance
    const k = coulS(c.sid) || couleur(c.parts[0].classe), px = 3.2 * z, pt = 1.5 * z, li = d => { let yy = y + pt; const W = w - px - 1.6 * z;
      yy += ecrire(m2h(c.a0) + ' – ' + m2h(c.a1), x + px, yy, W, 9.4 * z, true, NOIR, d);
      yy += ecrire('Salle ' + salle(c.salleId).num + (c.relais ? ' · relais' : ''), x + px, yy, W, 8.2 * z, true, fonce(k), d);
      yy += ecrire(partsC(c), x + px, yy, W, 8.2 * z, false, NOIR, d);
      if (c.avec.length) yy += ecrire('avec ' + nomsSurv(c.avec), x + px, yy, W, 7 * z, false, GRIS, d);
      if (c.pb) yy += ecrire('Conflit : ' + c.pb, x + px, yy, W, 7 * z, true, [185, 28, 28], d);
      return yy + pt - y; }, h = li(false);
    if (dess) { doc.setFillColor(...melange(k, 0.17)); doc.roundedRect(x, y, w, h, 1.3, 1.3, 'F'); doc.setFillColor(...RGB(k)); doc.roundedRect(x, y, 1.3, h, 0.6, 0.6, 'F');
      if (c.pb) { doc.setDrawColor(220, 38, 38); doc.setLineWidth(0.4); doc.roundedRect(x, y, w, h, 1.3, 1.3, 'S'); } li(true); }
    return h; };
  const CARTES = {
    creneau: (a, x, y, w, z, d) => creneau(a.c, x, y, w, z, d),
    personne: (a, x, y, w, z, d) => { // toutes les surveillances d'une personne sur la demi-journée
      const k = coulS(a.g.sid), m = 1.4 * z, faire = dd => { let yy = y + m; const e = k ? 3.6 * z : 0;
        if (dd && k) { doc.setFillColor(...RGB(k)); doc.circle(x + m + 1.5 * z, yy + 2 * z, 1.15 * z, 'F'); }
        yy += ecrire(a.g.nom, x + m + 0.6 + e, yy, w - 2 * m - 0.6 - e, 9.6 * z, true, k ? fonce(k) : NOIR, dd) + 0.7 * z;
        a.g.L.forEach((c, n) => { yy += (n ? 1 * z : 0) + creneau(c, x + m, yy + (n ? 1 * z : 0), w - 2 * m, z, dd); });
        return yy + m - y; }, h = faire(false);
      if (d) { doc.setFillColor(...(k ? melange(k, 0.05) : [255, 255, 255])); doc.setDrawColor(...(k ? melange(k, 0.75) : [214, 223, 234])); doc.setLineWidth(0.35); doc.roundedRect(x, y, w, h, 1.8, 1.8, 'FD'); faire(true); }
      return h; },
    etiquette: (a, x, y, w, z, d) => { // backup, rôle ou alerte
      const px = a.barre ? 3 * z : 2 * z, li = dd => { let yy = y + 1.1 * z; yy += ecrire(a.t, x + px, yy, w - px - 1.4 * z, 8.4 * z, true, a.texte, dd); if (a.s) yy += ecrire(a.s, x + px, yy, w - px - 1.4 * z, 7.2 * z, false, a.texte, dd); return yy + 1.1 * z - y; }, h = li(false);
      if (d) { doc.setFillColor(...a.fond); doc.roundedRect(x, y, w, h, 1.3, 1.3, 'F'); if (a.barre) { doc.setFillColor(...RGB(a.barre)); doc.roundedRect(x, y, 1.3, h, 0.6, 0.6, 'F'); } li(true); }
      return h; },
    vide: (a, x, y, w, z, d) => { const h = 8.4 * z * 0.3528 * 1.28 + 2 * z; if (d) { doc.setFont(F, 'normal'); doc.setFontSize(8.4 * z); doc.setTextColor(160, 172, 189); doc.text(tx(a.t), x + w / 2, y + h * 0.68, { align: 'center' }); } return h; } };
  const carte = (a, x, y, w, z, d) => CARTES[a.type](a, x, y, w, z, d);
  const BK = { fond: [207, 243, 250], texte: [14, 90, 110] }, KO = { fond: [254, 226, 226], texte: [185, 28, 28] }, RO = q => ({ fond: melange(coulRole(q), 0.15), texte: fonce(coulRole(q)) });
  const etiqBk = (id, nom, j, k) => { const t = etatBackup(id, j, k, R); return Object.assign({ type: 'etiquette', t: nom, s: t.txt, barre: coulS(id) }, t.ok ? BK : KO); };
  const lab = (t, coul, k) => { const z = zoneDemi(k); return { t, s: z[1] > z[0] ? m2h(z[0]) + ' – ' + m2h(z[1]) : '', coul }; };
  // Pages : { tete(y) → y, rangs: [{ lab, cells: [[cartes]] }] }
  let pages;
  if (mode === 'js') {
    const C = [].concat(...P.map(p => p.L.map(c => Object.assign({ nom: p.nom }, c))));
    pages = DEMI.map((d, k) => {
      const rangs = [{ lab: lab('Surveillance', k ? '#1A4E8A' : '#F26522', k), cells: J.map(j => parSurv(C.filter(c => c.jour === j && demiC(c) === k)).map(g => ({ type: 'personne', g }))
        .concat(R.filter(r => !r.surv.length && r.jour === j && demiC(r) === k).map(r => ({ type: 'etiquette', t: 'Sans surveillant', s: m2h(r.a0) + ' – ' + m2h(r.a1) + ' · Salle ' + salle(r.salleId).num, barre: '#f59e0b', fond: [255, 243, 205], texte: [146, 64, 14] })))) }];
      if (J.some(j => backupsDe(j, k).length)) rangs.push({ lab: { t: 'Backup', coul: '#0891b2' }, cells: J.map(j => backupsDe(j, k).map(b => etiqBk(b.id, b.nom, j, k))) });
      if (J.some(j => rolesDemi(j, k).length)) rangs.push({ lab: { t: 'Missions annexes', coul: '#7c3aed' }, cells: J.map(j => rolesDemi(j, k).map(q => Object.assign({ type: 'etiquette', t: q.nom, s: q.role, barre: coulS(q.id) }, RO(q.role)))) });
      return { titre: d, coul: k ? '#1A4E8A' : '#F26522', infos: [nb(new Set(C.filter(c => demiC(c) === k).map(c => c.sid)).size, 'surveillant'), k ? 'à partir de 12 h' : 'avant 12 h'], rangs }; });
  } else {
    pages = P.filter(p => X.svFiltre ? p.id === X.svFiltre : p.L.length || p.bk.length || p.ro.length).map(p => { const v = surv(p.id);
      return { titre: p.nom, avatar: true, coul: coulS(p.id) || '#1A4E8A', infos: [H1(dureeSurv(p.L)) + ' de surveillance', nb(p.L.length, 'créneau', 'créneaux')].concat(p.bk.length ? [nb(p.bk.length, 'demi-journée') + ' en backup'] : [], p.ro.length ? rolesPersonne(p.id).filter(x => x.role !== 'Backup').map(x => x.role) : []),
        rangs: DEMI.map((d, k) => ({ lab: lab(d, k ? '#1A4E8A' : '#F26522', k), cells: J.map(j => {
          const L = p.L.filter(c => c.jour === j && demiC(c) === k).map(c => ({ type: 'creneau', c })), pl = v && v.dispo && v.dispo[String(j)];
          if (p.bk.some(b => b.jour === j && b.demi === k)) L.push(Object.assign(etiqBk(p.id, 'Backup', j, k), { barre: '#0891b2' }));
          rolesDe(p.id, j, k).forEach(q => L.push(Object.assign({ type: 'etiquette', t: q, barre: coulRole(q) }, RO(q))));
          return L.length ? L : [{ type: 'vide', t: pl && !interZ([zoneDemi(k)], pl.map(x => [h2m(x[0]), h2m(x[1])])).length ? 'indisponible' : '—' }]; }) })) }; });
  }
  const PAD = 1.6, ESP = z => 1.3 * z;
  const hCell = (L, z) => L.reduce((t, a, n) => t + (n ? ESP(z) : 0) + carte(a, 0, 0, cw - 2 * PAD, z, false), 0) + 2 * PAD;
  const hMin = (r, z) => Math.max(15, ...r.cells.map(L => hCell(L, z)));
  const entete = pg => { // titre de la page, pastilles et jours ; renvoie le y du tableau
    let x = MX, y = TOP - 1; const k = RGB(pg.coul);
    if (pg.avatar) { doc.setFillColor(...k); doc.circle(MX + 5, y + 3.4, 5, 'F'); doc.setFont(F, 'bold'); doc.setFontSize(10); doc.setTextColor(...(fonce(pg.coul).join() === k.join() ? [255, 255, 255] : NOIR)); doc.text(tx(pg.titre.split(/\s+/).map(m => m[0]).slice(0, 2).join('').toUpperCase()), MX + 5, y + 4.7, { align: 'center' }); x += 13; }
    else { doc.setFillColor(...k); doc.roundedRect(MX, y, 2, 7, 1, 1, 'F'); x += 5; }
    doc.setFont(F, 'bold'); doc.setFontSize(15); doc.setTextColor(...fonce(pg.coul)); doc.text(tx(pg.titre), x, y + 5.3); x += doc.getTextWidth(tx(pg.titre)) + 5;
    pg.infos.forEach(t => { doc.setFont(F, 'bold'); doc.setFontSize(8); const w = doc.getTextWidth(tx(t)) + 5; if (x + w > PW - MX) return; doc.setFillColor(...melange(pg.coul, 0.12)); doc.roundedRect(x, y + 0.7, w, 5.6, 2.8, 2.8, 'F'); doc.setTextColor(...fonce(pg.coul)); doc.text(tx(t), x + 2.5, y + 4.5); x += w + 2; });
    y += 12;
    J.forEach((j, n) => { doc.setFillColor(26, 78, 138); doc.roundedRect(xj(n), y, cw, 8, 1.8, 1.8, 'F'); doc.setFont(F, 'bold'); doc.setFontSize(9.5); doc.setTextColor(255); doc.text(tx(libJour(j)), xj(n) + cw / 2, y + 5.3, { align: 'center' }); });
    return y + 8 + GAP; };
  const DISPO = BAS - (TOP + 11 + 8 + GAP);
  let premiere = true;
  pages.forEach(pg => {
    const total = z => pg.rangs.reduce((t, r) => t + hMin(r, z), 0) + GAP * (pg.rangs.length - 1);
    let z = 0.8; for (let q = 1.2; q >= 0.62; q -= 0.04) if (total(q) <= DISPO) { z = q; break; }
    if (!premiere) doc.addPage(); premiere = false; let y = entete(pg);
    pg.rangs.forEach(r => { let reste = r.cells.map(L => L.slice()), suite = false;
      do { // une rangée trop haute continue sur la page suivante, carte par carte : rien n'est coupé ni perdu
        let place = BAS - y; const tient = L => { let h = 2 * PAD, n = 0; for (const a of L) { const q = carte(a, 0, 0, cw - 2 * PAD, z, false) + (n ? ESP(z) : 0); if (h + q > place && !(n === 0 && place > DISPO - 1)) break; h += q; n++; } return n; };
        let N = reste.map(tient); if (place < 15 || (reste.some(L => L.length) && !N.some(Boolean))) { doc.addPage(); y = entete(pg); place = BAS - y; N = reste.map(tient); }
        const ici = reste.map((L, n) => L.slice(0, N[n])), h = Math.max(15, ...ici.map(L => hCell(L, z)));
        const c = r.lab.coul; doc.setFillColor(...melange(c, 0.14)); doc.roundedRect(MX, y, LAB, h, 1.8, 1.8, 'F'); doc.setFillColor(...RGB(c)); doc.roundedRect(MX, y, 1.6, h, 0.8, 0.8, 'F');
        const hl = ecrire(r.lab.t, 0, 0, LAB - 4, 9, true, NOIR, false); ecrire(r.lab.t, MX + 3.2, y + 3, LAB - 4, 9, true, fonce(c), true);
        if (r.lab.s || suite) ecrire(suite ? '(suite)' : r.lab.s, MX + 3.2, y + 3.4 + hl, LAB - 4, 7.2, false, GRIS, true);
        ici.forEach((L, n) => { doc.setFillColor(247, 249, 252); doc.roundedRect(xj(n), y, cw, h, 1.8, 1.8, 'F'); let yy = y + PAD; L.forEach(a => { yy += carte(a, xj(n) + PAD, yy, cw - 2 * PAD, z, true) + ESP(z); }); });
        reste = reste.map((L, n) => L.slice(N[n])); y += h + GAP; suite = true;
      } while (reste.some(L => L.length)); });
  });
  pdfHabiller(doc, lg, mode === 'sj' ? 'Emplois du temps des surveillants' : 'Surveillants par jour', F, tx); doc.save(nomFichier(titre, 'pdf'));
}
async function exportSurv(mode, format) {
  const B = mode === 'sj' ? blocsSurvJours() : blocsSemaineSurv(), qui = mode === 'sj' && X.svFiltre && B[0] ? ' - ' + B[0].titre : '';
  const titre = (mode === 'sj' ? 'Emplois du temps des surveillants' : 'Surveillants par jour') + qui, nj = S().nbJours;
  if (!B.length || !B.some(b => b.rows.some(r => r.slice(1).some(Boolean)))) { msg('Rien à exporter : aucune surveillance, aucun backup ni rôle.', false); return; }
  try {
    if (format === 'xlsx') {
      msg('Préparation du fichier Excel…'); await libExcel();
      const wb = XS.utils.book_new(); XS.utils.book_append_sheet(wb, feuille(titre, B, [15].concat(Array.from({ length: nj }, () => 30))), mode === 'sj' ? 'Surveillants x jours' : 'Semaine x surveillants');
      XS.writeFile(wb, nomFichier(titre, 'xlsx')); msg('Fichier Excel téléchargé ✓');
      return;
    }
    await pdfSurv(mode, titre);
    msg('PDF téléchargé ✓' + (mode === 'sj' ? ' — une page par surveillant' : ' — matin / après-midi'));
  } catch (e) { msg('Export impossible : ' + e.message, false); }
}
function vGlobale() {
  const s = S();
  const choix = `<div class="flex gap-2 flex-wrap items-center mb-3"><span class="text-xs font-black uppercase text-gray-400">Vue</span>${[['chrono', 'Chronologie salles / surveillants'], ['cj', 'Classes × jours'], ['jc', 'Jours × classes'], ['sj', 'Surveillants × jours'], ['js', 'Semaine × surveillants']].map(([k, l]) => `<button class="ex-b sm ${X.gVue === k ? 'pri' : ''}" onclick="EXSIM.gVue('${k}')">${l}</button>`).join('')}
    ${X.gVue === 'sj' && s.surveillants.length ? `<select style="width:auto;max-width:240px;height:32px;font-size:12px" onchange="EXSIM.svFiltre(this.value)"><option value="">Tous les surveillants</option>${personnesSurv().map(p => `<option value="${esc(p.id)}" ${X.svFiltre === p.id ? 'selected' : ''}>${esc(p.nom)}</option>`).join('')}</select>` : ''}
    ${X.gVue !== 'chrono' ? `<span style="flex:1"></span>${s.optim ? `<button class="ex-b sm ${X.etatVersion === 'init' ? 'pri' : ''}" onclick="EXSIM.version('init')">Avant optimisation</button><button class="ex-b sm ${X.etatVersion === 'optim' ? 'vio' : ''}" onclick="EXSIM.version('optim')">Après optimisation</button>` : ''}
      <button class="ex-b sm" onclick="EXSIM.exportGrille('${X.gVue}','xlsx')">⬇ Excel</button><button class="ex-b sm ora" onclick="EXSIM.exportGrille('${X.gVue}','pdf')">⬇ PDF</button>` : ''}</div>`;
  return choix + (X.gVue === 'chrono' ? vBackup() + vChrono() : (X.gVue === 'sj' ? vCouleurs() + vSurvJours() : X.gVue === 'js' ? vCouleurs() + vSemaineSurv() : vGrille(X.gVue)) + vBackup());
}
function vChrono() {
  const s = S(), an = analyse(), D0 = h0(), D1 = h1(), span = D1 - D0, pct = m => ((m - D0) / span * 100).toFixed(3) + '%';
  const version = s.optim ? X.etatVersion : 'init', rows = affectations(version);
  const jours = X.jourVue === 'tous' ? Array.from({ length: s.nbJours }, (_, j) => j) : [+X.jourVue];
  const blocTitre = r => `${libJour(r.jour)} ${m2h(r.a0)}–${m2h(r.a1)} · Salle ${salle(r.salleId).num} · ${r.parts.map(p => p.classe + ' (' + p.n + ') ' + (p.matiere || '')).join(' + ')} · Surveillance : ${r.surv.length ? nomsSurv(r.surv, r) : 'aucune'}`;
  const bloc = (r, lab, cs) => { const c = cs || couleur(r.parts[0].classe), multi = !cs && r.parts.length > 1;
    return `<div class="bk" style="left:${pct(r.a0)};width:calc(${((r.a1 - r.a0) / span * 100).toFixed(3)}% - 2px);background:${multi ? 'linear-gradient(90deg,' + r.parts.map(p => couleur(p.classe) + '2e').join(',') + ')' : c + '24'};border-left-color:${c}" title="${esc(blocTitre(r))}" onclick="EXSIM.editer('${r.parts[0].epId}')">${esc(lab)}</div>`; };
  const graduations = `<div class="ex-tl" style="border:0"><div></div><div style="position:relative;height:16px">${Array.from({ length: Math.floor(span / 60) + 1 }, (_, k) => D0 + k * 60).filter(m => m <= D1).map(m => `<span style="position:absolute;left:${pct(m)};font-size:10px;color:#94a3b8;font-weight:700;transform:translateX(-50%)">${m2h(m).replace(':00', 'h')}</span>`).join('')}</div></div>`;
  const tracks = `--h:${(60 / span * 100).toFixed(4)}%`;
  const jourHtml = jours.map(j => {
    const R = rows.filter(r => r.jour === j);
    const lignesSalles = s.salles.map(x => { const L = R.filter(r => r.salleId === x.id);
      return `<div class="ex-tl"><div class="lb">🏫 ${esc(x.num)} <span class="text-gray-400">· ${capSalle(x.id)}</span></div><div class="tr" style="${tracks}">${L.map(r => bloc(r, r.parts.map(p => p.classe).join(' + ') + ' · ' + r.parts.map(p => p.matiere || '').filter(Boolean).join(' / '))).join('')}</div></div>`; }).join('');
    const lignesSurv = s.surveillants.map(v => {
      const pl = v.dispo[String(j)], na = [];
      if (pl) { let t = D0; pl.slice().sort((a, b) => h2m(a[0]) - h2m(b[0])).forEach(p => { if (h2m(p[0]) > t) na.push([t, Math.min(D1, h2m(p[0]))]); t = Math.max(t, h2m(p[1])); }); if (t < D1) na.push([t, D1]); }
      const L = R.filter(r => r.surv.includes(v.id)).map(r => { const w = fenR(r, v.id); return Object.assign({}, r, { a0: w[0], a1: w[1] }); });
      return `<div class="ex-tl"><div class="lb">👁 ${esc(v.nom)}</div><div class="tr" style="${tracks}">${na.filter(z => z[1] > z[0]).map(z => `<div class="na" style="left:${pct(Math.max(D0, z[0]))};width:${((Math.min(D1, z[1]) - Math.max(D0, z[0])) / span * 100).toFixed(3)}%" title="Non disponible"></div>`).join('')}${L.map(r => bloc(r, 'Salle ' + salle(r.salleId).num + ' · ' + r.parts.map(p => p.classe).join(' + '), coulS(v.id))).join('')}</div></div>`; }).join('');
    return `<div class="ex-card"><h3 style="color:#1A4E8A;font-size:13px">${esc(libJour(j))}</h3>${graduations}${lignesSalles}
      <div class="text-xs font-black uppercase text-gray-400 mt-3 mb-1">Surveillants <span class="normal-case font-semibold">(hachuré = non disponible)</span></div>${lignesSurv}</div>`;
  }).join('');
  const lst = (L, coul, titre) => L.length ? `<div class="ex-card" style="border-color:${coul}"><h3 style="color:${coul}">${titre} (${L.length})</h3><div style="max-height:220px;overflow:auto;font-size:12.5px;line-height:1.7">${L.map(c => `<div>${c.ids.length ? `<a href="#" onclick="event.preventDefault();EXSIM.editer('${c.ids[0]}')" style="color:inherit">${esc(c.txt)}</a>` : esc(c.txt)}</div>`).join('')}</div></div>` : '';
  return `${lst(an.conflits, '#dc2626', '⛔ Conflits à corriger')}${lst(an.alertes, '#b45309', '⚠ Points d\'attention')}
    ${!an.conflits.length && !an.alertes.length && s.epreuves.length ? '<div class="ex-ok">✓ Aucun conflit ni point d\'attention.</div>' : ''}
    <div class="flex gap-2 flex-wrap items-center mb-3">${['tous'].concat(Array.from({ length: s.nbJours }, (_, j) => String(j))).map(k => `<button class="ex-b sm ${String(X.jourVue) === k ? 'pri' : ''}" onclick="EXSIM.jourVue('${k}')">${k === 'tous' ? 'Toute la semaine' : esc(libJour(+k))}</button>`).join('')}
      ${s.optim ? `<span style="flex:1"></span><button class="ex-b sm ${version === 'init' ? 'pri' : ''}" onclick="EXSIM.version('init')">Avant optimisation</button><button class="ex-b sm ${version === 'optim' ? 'vio' : ''}" onclick="EXSIM.version('optim')">Après optimisation</button>` : ''}</div>
    <div class="flex gap-3 flex-wrap mb-3">${s.classes.map(c => `<span class="ex-chip"><span class="ex-dot" style="background:${couleur(c.classe)}"></span>${esc(c.classe)}</span>`).join('')}</div>
    ${s.salles.length ? jourHtml : '<div class="ex-card">Aucune salle sélectionnée.</div>'}`;
}

/* ---------- 7. États ---------- */
function etatsHtml(vue, filtre, version) {
  const s = S(), R = affectations(version), H = m => (m / 60).toFixed(1).replace('.', ',') + ' h';
  const survN = (L, r) => L.map(x => esc((surv(x) || { nom: '?' }).nom) + (r && r.cren && r.cren[x] ? ' <span class="text-gray-400">(' + libZ([fenR(r, x)]) + ')</span>' : '')).join(', ') || '<span style="color:#b45309">—</span>';
  const ligneJ = r => `<td>${esc(libJour(r.jour))}</td><td>${m2h(r.a0)}–${m2h(r.a1)}</td>`;
  const sec = (titre, sous, corps) => `<section class="ex-card ex-etat"><h3 style="color:#1A4E8A;font-size:14px;text-transform:none;letter-spacing:0">${titre}</h3><p class="text-xs text-gray-500" style="margin:-6px 0 8px">${sous}</p>${corps}</section>`;
  if (vue === 'salle') return s.salles.filter(x => !filtre || x.id === filtre).map(x => {
    const L = R.filter(r => r.salleId === x.id), occ = L.reduce((t, r) => t + r.a1 - r.a0, 0), dispo = (h1() - h0()) * s.nbJours;
    return sec(`🏫 Salle ${esc(x.num)} — ${esc(x.campus)}`, `${capSalle(x.id)} places · occupée ${H(occ)} sur ${H(dispo)} (${dispo ? Math.round(occ / dispo * 100) : 0} %)`,
      L.length ? `<table class="ex-tbl"><thead><tr><th>Jour</th><th>Horaires</th><th>Classe(s) · matière</th><th>Effectif</th><th>Surveillants</th></tr></thead><tbody>${L.map(r => `<tr>${ligneJ(r)}<td>${r.parts.map(p => `<span class="ex-dot" style="display:inline-block;background:${couleur(p.classe)}"></span> <b>${esc(p.classe)}</b> · ${esc(p.matiere || '')} <span class="text-gray-400">${m2h(p.a0)}–${m2h(p.a1)}</span>`).join('<br>')}</td><td>${r.parts.reduce((t, p) => t + p.n, 0)} / ${capSalle(x.id)}</td><td>${survN(r.surv)}</td></tr>`).join('')}</tbody></table>` : '<p class="text-sm text-gray-400">Salle libre toute la semaine.</p>');
  }).join('');
  if (vue === 'classe') return s.classes.filter(c => !filtre || c.classe === filtre).map(c => {
    const E = s.epreuves.filter(e => e.classe === c.classe), tot = E.reduce((t, e) => t + h2m(e.fin) - h2m(e.debut), 0);
    return sec(`<span class="ex-dot" style="display:inline-block;background:${couleur(c.classe)}"></span> ${esc(c.classe)}`, `${effectif(c.classe)} étudiant(s) · ${E.length} épreuve(s) · ${H(tot)}`,
      E.length ? `<table class="ex-tbl"><thead><tr><th>Jour</th><th>Horaires</th><th>Matière</th><th>Salle(s) · effectif</th><th>Surveillants</th></tr></thead><tbody>${E.map(e => {
        const L = R.filter(r => r.parts.some(p => p.epId === e.id));
        return `<tr><td>${esc(libJour(e.jour))}</td><td>${e.debut}–${e.fin}</td><td><b>${esc(e.matiere || 'Épreuve')}</b>${e.note ? `<div class="text-xs text-gray-500">${esc(e.note)}</div>` : ''}</td>
          <td>${L.map(r => `Salle ${esc(salle(r.salleId).num)} · ${r.parts.filter(p => p.epId === e.id).reduce((t, p) => t + p.n, 0)} étu.${r.parts.length > 1 ? ' <span class="text-gray-400">(avec ' + esc(r.parts.filter(p => p.epId !== e.id).map(p => p.classe).join(', ')) + ')</span>' : ''}`).join('<br>') || '—'}</td>
          <td>${L.map(r => survN(r.surv, r)).join('<br>')}</td></tr>`; }).join('')}</tbody></table>` : '<p class="text-sm text-gray-400">Aucune épreuve.</p>');
  }).join('');
  return s.surveillants.filter(v => !filtre || v.id === filtre).map(v => {
    const L = R.filter(r => r.surv.includes(v.id)).map(r => { const w = fenR(r, v.id); return Object.assign({}, r, { a0: w[0], a1: w[1], cren: null, crenAutres: r }); }), tot = L.reduce((t, r) => t + r.a1 - r.a0, 0);
    return sec(`👁 ${esc(v.nom)}`, `${H(tot)} de surveillance · disponibilités : ${Array.from({ length: s.nbJours }, (_, j) => JOURS[j].slice(0, 3) + '. ' + dispoTexte(v, j)).map(esc).join(' · ')}`,
      L.length ? `<table class="ex-tbl"><thead><tr><th>Jour</th><th>Horaires</th><th>Salle</th><th>Classe(s) · matière</th><th>Avec</th></tr></thead><tbody>${L.map(r => `<tr>${ligneJ(r)}<td><b>Salle ${esc(salle(r.salleId).num)}</b></td><td>${r.parts.map(p => esc(p.classe) + ' · ' + esc(p.matiere || '')).join('<br>')}</td><td>${survN(r.surv.filter(x => x !== v.id), r.crenAutres)}</td></tr>`).join('')}</tbody></table>` : '<p class="text-sm text-gray-400">Aucune surveillance.</p>');
  }).join('');
}
function vEtats() {
  const s = S(), version = s.optim ? X.etatVersion : 'init';
  const opts = X.etatVue === 'salle' ? s.salles.map(x => [x.id, 'Salle ' + x.num + ' — ' + x.campus]) : X.etatVue === 'classe' ? s.classes.map(c => [c.classe, c.classe]) : s.surveillants.map(v => [v.id, v.nom]);
  if (X.etatFiltre && !opts.some(o => o[0] === X.etatFiltre)) X.etatFiltre = '';
  return `<div class="ex-sect">
    ${[['salle', '🏫 Par salle'], ['classe', '🎓 Par classe'], ['surv', '👁 Par surveillant']].map(([k, l]) => `<button class="ex-b ${X.etatVue === k ? 'pri' : ''}" onclick="EXSIM.etatVue('${k}')">${l}</button>`).join('')}
    <select style="max-width:260px" onchange="EXSIM.etatFiltre(this.value)"><option value="">Tous</option>${opts.map(o => `<option value="${esc(o[0])}" ${o[0] === X.etatFiltre ? 'selected' : ''}>${esc(o[1])}</option>`).join('')}</select>
    ${s.optim ? `<button class="ex-b sm ${version === 'init' ? 'pri' : ''}" onclick="EXSIM.version('init')">Avant optimisation</button><button class="ex-b sm ${version === 'optim' ? 'vio' : ''}" onclick="EXSIM.version('optim')">Après optimisation</button>` : ''}
    <span style="flex:1"></span><button class="ex-b" onclick="EXSIM.exportExcel()">⬇ Excel (simulation complète)</button><button class="ex-b ora" onclick="EXSIM.pdfEtat()">⬇ PDF de cette vue</button><button class="ex-b ora" onclick="EXSIM.burVoir()">🏷️ Étiquettes (par salle ou de A à Z)</button></div>
    ${etatsHtml(X.etatVue, X.etatFiltre, version) || '<div class="ex-card">Rien à afficher.</div>'}`;
}
/* ---------- terminer / rouvrir / enregistrer ---------- */
function bloquants() { const an = analyse(); return { an, L: an.conflits.concat(an.alertes.filter(a => a.type === 'sansSalle' || a.type === 'sansSurv')) }; }
async function terminer() {
  const s = S(), { an, L } = bloquants();
  if (!s.epreuves.length) { msg('Aucune épreuve planifiée.', false); return; }
  if (L.length) { msg(`Impossible de terminer : ${L.length} point(s) bloquant(s) (conflits, épreuves sans salle ou sans surveillant).`, false); onglet('globale'); return; }
  const vides = an.alertes.filter(a => a.type === 'classeVide');
  if (!confirm((vides.length ? `Attention : ${vides.length} classe(s) sans épreuve (${vides.map(v => v.txt.split(' — ')[0]).join(', ')}).\n\n` : '') + 'Terminer la semaine ? Elle passera en lecture seule et l\'optimisation sera débloquée.')) return;
  s.statut = 'terminee'; X.dirty = true;
  if (!(await enregistrer())) { s.statut = 'brouillon'; rendre(); return; }
  onglet('optim'); rendreTop();
}
async function rouvrir() {
  const s = S();
  if (!confirm('Rouvrir la semaine pour la modifier ?' + (s.optim ? '\n\nL\'optimisation et les plans de classe seront effacés (vous pourrez les recalculer après avoir terminé à nouveau).' : ''))) return;
  const sv = { statut: s.statut, optim: s.optim };
  s.statut = 'brouillon'; s.optim = null; X.prop = null; X.dirty = true;
  if (!(await enregistrer())) { Object.assign(s, sv); }
  rendre();
}
async function enregistrer() {
  if (!X.ecriture) return false;
  const s = S(); if (!String(s.titre || '').trim()) { msg('Donnez un titre à la simulation (onglet Paramètres).', false); onglet('params'); return false; }
  const b = $('exSave'); if (b) { b.disabled = true; b.textContent = 'Enregistrement…'; }
  try {
    s.preaudit = !s.optim && X.prop ? { prop: X.prop, prm: X.prmOptim || null, date: new Date().toISOString() } : null;   // pré-audit / proposition + toutes les retouches
    const r = await api('exsim', { op: 'enregistrer', id: X.id || '', version: X.version, sim: JSON.stringify(s) });
    if (!r.success) { msg(r.message, false); return false; }
    X.id = r.id; X.version = r.version; X.dirty = false; X.propModif = false; msg('Simulation enregistrée ✓' + (s.preaudit ? ' — pré-audit, dispositions et ajustements compris' : '') + (r.fichesFormateurs ? ` — ${r.fichesFormateurs} fiche(s) du personnel encadrant mise(s) à jour` : '')); if (r.erreurFormateurs) msg('Simulation enregistrée, mais les fiches du personnel encadrant n\'ont pas pu être mises à jour. Utilisez « Actualiser depuis les simulations ».', false); return true;
  } catch (e) { msg('Erreur réseau : ' + e.message, false); return false; }
  finally { rendreTop(); }
}

/* ---------- 8. Optimisation & plans de classe ---------- */
function sieges(salleId) { // places dans l'ordre de lecture, coordonnées en px
  const R = rangsSalle(salleId), p = plan(salleId), out = [];
  if (R) {
    const w = 112, h = 46, gs = 4, allee = 46, larg = r => r.reduce((t, b) => t + b * w + (b - 1) * gs, 0) + (r.length - 1) * allee;
    const W = Math.max(420, 60 + Math.max(0, ...R.map(larg))), pos = profPos(salleId), avant = pos[0] !== 'f', pw = 200, ph = 44;
    const y0 = avant ? 24 + ph + 24 : 50;
    R.forEach((r, ri) => { let x = (W - larg(r)) / 2; const y = y0 + ri * (h + 26); r.forEach(b => { for (let i = 0; i < b; i++) out.push({ x: x + i * (w + gs), y, w, h }); x += b * w + (b - 1) * gs + allee; }); });
    const yR = y0 + R.length * (h + 26), py = avant ? 24 : yR + 4, px = pos[1] === 'g' ? 20 : pos[1] === 'd' ? W - pw - 20 : (W - pw) / 2;
    return { L: out, W, H: avant ? yR + 20 : py + ph + 16, plan: false, rangs: R, prof: { x: px, y: py, w: pw, h: ph } };
  }
  if (p) {
    p.bureaux.filter(b => b.type !== 'prof').slice().sort((a, b) => a.y - b.y || a.x - b.x).forEach(b => {
      const n = (b.places || []).length || 1, w = (b.w - 8) / n;
      for (let i = 0; i < n; i++) out.push({ x: b.x + 4 + i * w, y: b.y + 16, w: w - 3, h: Math.max(26, b.h - 20) });
    });
    const pb = p.bureaux.find(b => b.type === 'prof');
    return { L: out, W: p.largeur || 900, H: p.hauteur || 600, plan: true, prof: pb ? { x: pb.x, y: pb.y, w: pb.w || 160, h: pb.h || 44 } : null };
  }
  const cap = Math.max(1, capSalle(salleId)), cols = Math.max(4, Math.round(Math.sqrt(cap * 1.6))), w = 112, h = 46;
  for (let i = 0; i < cap; i++) { const r = Math.floor(i / cols), c = i % cols; out.push({ x: 20 + c * (w + 10) + Math.floor(c / 2) * 18, y: 50 + r * (h + 22), w, h }); }
  return { L: out, W: 40 + cols * (w + 10) + Math.floor(cols / 2) * 18, H: 70 + Math.ceil(cap / cols) * (h + 22), plan: false };
}
function voisins(L) {
  return L.map((a, i) => L.map((b, j) => j).filter(j => j !== i && Math.abs((L[j].x + L[j].w / 2) - (a.x + a.w / 2)) <= a.w * 1.45 && Math.abs((L[j].y + L[j].h / 2) - (a.y + a.h / 2)) <= a.h * 1.7));
}
// Règle HECG : une place = un seul étudiant pour toute la demi-journée ; un étudiant qui a plusieurs écrits garde sa place
const cleE = (e, p) => e.id || ((e.classe || p.classe) + '|' + e.nom);
const nbEtus = g => new Set((g.places || []).concat(g.restants || []).map(p => cleE(p, p))).size;
const uniqEtus = L => { const vu = new Set(); return L.filter(p => { const k = cleE(p, p); if (vu.has(k)) return false; vu.add(k); return true; }); };
function placer(g, prm) {
  if (prm.binome) return placerB(g);
  const G = sieges(g.salleId), L = G.L, V = voisins(L), classeOf = [], seatOf = {}, Q = {}, vu = new Set();
  g.parts.slice().sort((a, b) => a.a0 - b.a0).forEach(p => (p.etus || []).forEach(e => { const k = cleE(e, p); if (vu.has(k)) return; vu.add(k); (Q[p.classe] = Q[p.classe] || []).push(k); }));
  let ordre = L.map((_, i) => i);
  if (prm.unSurDeux && vu.size * 2 <= L.length) { // damier : rangées décalées, une place sur deux
    const rangs = {}; L.forEach((s, i) => { const k = Math.round(s.y / 10); (rangs[k] = rangs[k] || []).push(i); });
    const prim = []; Object.keys(rangs).sort((a, b) => a - b).forEach((k, r) => rangs[k].sort((a, b) => L[a].x - L[b].x).forEach((i, c) => { if ((c + r) % 2 === 0) prim.push(i); }));
    ordre = prim.concat(ordre.filter(i => !prim.includes(i)));
  }
  for (const i of ordre) {
    const cands = Object.keys(Q).filter(c => Q[c].length); if (!cands.length) break;
    const score = c => V[i].filter(j => classeOf[j] === c).length * 1000 - Q[c].length;
    cands.sort((a, b) => score(a) - score(b));
    const c = cands[0]; seatOf[Q[c].shift()] = i; classeOf[i] = c;
  }
  const places = [], rest = [];
  g.parts.forEach(p => (p.etus || []).forEach(e => { const st = seatOf[cleE(e, p)];
    if (st == null) rest.push({ id: e.id, nom: e.nom, classe: p.classe, epId: p.epId }); else places.push({ s: st, id: e.id, nom: e.nom, classe: p.classe, epId: p.epId }); }));
  g.places = places; g.restants = rest; g.nonPlaces = new Set(rest.map(e => cleE(e, e))).size;
}
// ----- Stratégie « bureaux de 2 » : 2 épreuves max par salle, jamais la même épreuve / classe / année côte à côte -----
// Niveau = diplôme + année (BTS CG 1A et BTS CG 1B → même niveau ; DCG 2 et DCG 3 → niveaux différents)
function niveau(c) { const x = norm(c).replace(/^AIX_?/, '').replace(/_?AIX$/, '').replace(/[^A-Z0-9]/g, ''), an = (x.match(/\d/) || [''])[0]; return x.replace(/\d[A-Z]?$/, '').replace(/\d/g, '') + an; }
function compatibles(a, b) { return a.epId !== b.epId && a.classe !== b.classe && niveau(a.classe) !== niveau(b.classe); }
// Bureaux de 2 places (plan enregistré : places de chaque bureau groupées par 2 ; grille auto : colonnes appariées)
function bureaux(salleId) {
  const G = sieges(salleId), L = G.L, desks = [], R = rangsSalle(salleId), p = plan(salleId); let k = 0;
  if (R) R.forEach(r => r.forEach(b => { const d = []; for (let i = 0; i < b; i++) d.push(k++); desks.push(d); }));
  else if (p) p.bureaux.filter(b => b.type !== 'prof').slice().sort((a, b) => a.y - b.y || a.x - b.x).forEach(b => { const n = (b.places || []).length || 1, d = []; for (let i = 0; i < n; i++) d.push(k++); desks.push(d); });
  else for (let i = 0; i < L.length; i += 2) desks.push(i + 1 < L.length ? [i, i + 1] : [i]);
  return { G, desks };
}
// places alternées dans chaque bureau : côté 0 = 1re, 3e… place (+ bureaux individuels), côté 1 = 2e, 4e… (bureau de 3 : A B A)
// côté 1 : + les bureaux impairs de 3 places et plus, retournables (B A B) ; le total reste borné par capSalle
const capCote = (id, c) => { const D = bureaux(id).desks; return D.reduce((t, d) => t + d.filter((_, i) => i % 2 === c).length, 0) + (c === 1 ? D.filter(d => d.length >= 3 && d.length % 2 === 1).length : 0); };
function placerB(g) {
  const { desks } = bureaux(g.salleId), places = [], rest = [], seatOf = {}, pris = new Set();
  // besoin de chaque côté = nombre d'étudiants distincts (une place pour toute la demi-journée)
  const dist = c => { const E = new Set(); g.parts.filter(p => (p.cote === 1 ? 1 : 0) === c).forEach(p => (p.etus || []).forEach(e => E.add(cleE(e, p)))); return E.size; };
  // bureaux de 3 (ou impairs) : orientation A B A ou B A B choisie pour équilibrer les deux classes
  const flip = new Set();
  let cap0 = desks.reduce((t, d) => t + d.filter((_, i) => i % 2 === 0).length, 0), cap1 = desks.reduce((t, d) => t + d.filter((_, i) => i % 2 === 1).length, 0);
  const n0 = dist(0), n1 = dist(1);
  desks.forEach((d, j) => { if (n1 > cap1 && cap0 - 1 >= n0 && d.length >= 3 && d.length % 2 === 1) { flip.add(j); cap0--; cap1++; } });
  const cotes = [0, 1].map(c => [].concat(...desks.map((d, j) => d.filter((_, i) => (i + (flip.has(j) ? 1 : 0)) % 2 === c)))), ptr = [0, 0];
  g.parts.slice().sort((a, b) => a.a0 - b.a0).forEach(p => {
    const c = p.cote === 1 ? 1 : 0, Ls = cotes[c];
    (p.etus || []).forEach(e => { const k = cleE(e, p); let st = seatOf[k];
      if (st == null) { while (ptr[c] < Ls.length && pris.has(Ls[ptr[c]])) ptr[c]++;
        if (ptr[c] >= Ls.length) { rest.push({ id: e.id, nom: e.nom, classe: p.classe, epId: p.epId }); return; }
        st = Ls[ptr[c]++]; pris.add(st); seatOf[k] = st; }
      places.push({ s: st, id: e.id, nom: e.nom, classe: p.classe, epId: p.epId }); });
  });
  g.places = places; g.restants = rest; g.nonPlaces = new Set(rest.map(e => cleE(e, e))).size;
}
function pic(parts, a0, a1) { const pts = [a0].concat(parts.map(p => p.a0).filter(t => t > a0 && t < a1)); return Math.max(0, ...pts.map(t => parts.filter(p => p.a0 <= t && t < p.a1).reduce((s, p) => s + p.n, 0))); }
function optimiser(prm) {
  const s = S(), selS = new Set(prm.salles), selC = new Set(prm.classes), B = !!prm.binome, M2 = B || !!prm.max2;
  const items = [], fixes = [];
  s.epreuves.forEach(e => {
    const a0 = h2m(e.debut), a1 = h2m(e.fin);
    if (!estOral(e) && selC.has(e.classe) && e.salles.every(sa => selS.has(sa.id))) {
      const etus = presents(e.classe).map(x => ({ id: x.id, nom: x.nom })).sort((a, b) => nomTri(a.nom).localeCompare(nomTri(b.nom), 'fr'));
      const n = effPresent(e.classe); while (etus.length < n) etus.push({ id: '', nom: 'Étudiant ' + (etus.length + 1) });
      items.push({ e, a0, a1, jour: e.jour, etus, n: etus.length });
    } else e.salles.forEach(sa => fixes.push({ jour: e.jour, a0, a1, salleId: sa.id, surv: sa.surv, cren: sa.cren }));
  });
  const occupe = []; fixes.forEach(f => f.surv.forEach(sid => { const w = fenR(f, sid); occupe.push({ sid, jour: f.jour, a0: w[0], a1: w[1] }); }));
  // unités : une classe sur une demi-journée, avec tous ses écrits — elle n'occupe qu'une place par étudiant pour toute la demi-journée
  const unites = [], UX = {};
  items.forEach(it => { const d = it.a0 < 12 * 60 ? 0 : 1, key = d + '|' + it.e.classe; let u = UX[key];
    if (!u) { u = UX[key] = { e: { id: 'U' + key, classe: it.e.classe, matiere: '' }, jour: it.jour, demi: d, a0: d ? 12 * 60 : 0, a1: d ? 24 * 60 : 12 * 60, ra0: it.a0, ra1: it.a1, etus: it.etus, n: it.n, its: [] }; unites.push(u); }
    u.its.push(it); u.ra0 = Math.min(u.ra0, it.a0); u.ra1 = Math.max(u.ra1, it.a1); u.e.matiere = u.its.map(x => x.e.matiere || 'épreuve').join(' / '); });
  const groupes = [], sansPlace = [];
  {
    [0, 1].map(d => unites.filter(u => u.demi === d)).filter(C => C.length).forEach(C => {
      const j = C[0].demi, lib = j ? "l'après-midi" : 'le matin';
      // salle libre pour une unité : libre à chacun de ses écrits de la semaine (épreuves figées, oraux)
      const libreU = (id, u) => u.its.every(x => !fixes.some(f => f.jour === x.jour && f.salleId === id && ov(f.a0, f.a1, x.a0, x.a1)));
      const libreCap = (r, it) => {
        if (!libreU(r.id, it)) return 0;
        // jamais deux épreuves de la même classe dans la même salle en même temps (oraux simultanés)
        if (r.parts.some(p => p.epId !== it.e.id && p.classe === it.e.classe && ov(p.a0, p.a1, it.a0, it.a1))) return 0;
        if (!prm.melanger && r.parts.some(p => p.classe !== it.e.classe && ov(p.a0, p.a1, it.a0, it.a1))) return 0;
        const O = r.parts.filter(p => ov(p.a0, p.a1, it.a0, it.a1)), autres = O.filter(p => p.epId !== it.e.id);
        if (M2 && new Set(autres.map(p => p.epId)).size >= 2) return 0;   // 2 épreuves différentes au plus dans la salle
        if (!B) return r.cap - pic(O, it.a0, it.a1);
        if (autres.some(p => !compatibles(p, { epId: it.e.id, classe: it.e.classe }))) return 0;
        const c = coteDe(r, it);
        return Math.min(capCote(r.id, c) - pic(O.filter(p => p.cote === c), it.a0, it.a1), r.cap - pic(O, it.a0, it.a1));
      };
      // côté du bureau : à l'opposé de l'autre épreuve présente, sinon le même que les autres morceaux de cette épreuve, sinon gauche
      const coteDe = (r, it) => { const O = r.parts.filter(p => ov(p.a0, p.a1, it.a0, it.a1)), a = O.find(p => p.epId !== it.e.id), m = O.find(p => p.epId === it.e.id);
        return a ? 1 - a.cote : m ? m.cote : 0; };
      const tient = (x, parts) => { const lo = Math.min(...parts.map(p => p.a0)), hi = Math.max(...parts.map(p => p.a1));
        return B ? [0, 1].every(c => pic(parts.filter(p => p.cote === c), lo, hi) <= capCote(x.id, c)) && pic(parts, lo, hi) <= x.cap : pic(parts, lo, hi) <= x.cap; };
      // remplissage pour un ordre d'épreuves donné (premier qui convient, ouverture de la plus grande salle libre, puis réduction)
      const remplir = ordre => {
        const rooms = [...selS].map(id => ({ id, cap: capSalle(id), parts: [] })).filter(r => r.cap > 0).sort((a, b) => b.cap - a.cap), manques = [];
        ordre.forEach(it => {
          let rest = it.n, off = 0;
          while (rest > 0) {
            const used = rooms.filter(r => r.parts.length), unused = rooms.filter(r => !r.parts.length);
            let r = used.filter(x => libreCap(x, it) >= rest).sort((a, b) => libreCap(a, it) - libreCap(b, it))[0];
            if (!r) r = unused.filter(x => libreCap(x, it) > 0).sort((a, b) => libreCap(b, it) - libreCap(a, it))[0];
            if (!r) r = used.filter(x => libreCap(x, it) > 0).sort((a, b) => libreCap(b, it) - libreCap(a, it))[0];
            if (!r) { manques.push(`${it.e.classe} · écrits ${lib} : ${rest} étudiant(s) sans place`); break; }
            const k = Math.min(rest, libreCap(r, it));
            r.parts.push({ epId: it.e.id, classe: it.e.classe, matiere: it.e.matiere, a0: it.a0, a1: it.a1, ra0: it.ra0, ra1: it.ra1, u: it, n: k, etus: it.etus.slice(off, off + k), cote: B ? coteDe(r, it) : undefined });
            off += k; rest -= k;
          }
        });
        // réduction : chaque salle utilisée est remplacée par une salle plus petite libre si elle suffit
        rooms.filter(r => r.parts.length).sort((a, b) => b.cap - a.cap).forEach(r => {
          const alt = rooms.filter(x => !x.parts.length && x.cap < r.cap && tient(x, r.parts) && r.parts.every(p => libreU(x.id, p.u))).sort((a, b) => a.cap - b.cap)[0];
          if (alt) { alt.parts = r.parts; r.parts = []; }
        });
        const U = rooms.filter(r => r.parts.length);
        // score : élèves sans place, puis nombre de salles, puis places mobilisées, puis classes coupées en plusieurs salles
        return { rooms, manques, score: [manques.length, U.length, U.reduce((t, r) => t + r.cap, 0), U.reduce((t, r) => t + r.parts.length, 0)] };
      };
      // plusieurs ordres essayés (tri par effectif + mélanges reproductibles) : on garde le meilleur
      let graine = 7 + j * 101 + C.length;   // j = demi-journée
      const alea = () => { graine = (graine * 16807) % 2147483647; return graine / 2147483647; };
      const ordres = [C.slice().sort((a, b) => b.n - a.n), C.slice().sort((a, b) => a.n - b.n)];
      for (let t = 0; t < (C.length > 1 ? 300 : 0); t++) { const o = C.slice(); for (let i = o.length - 1; i > 0; i--) { const k = Math.floor(alea() * (i + 1)); [o[i], o[k]] = [o[k], o[i]]; } ordres.push(o); }
      let best = null;
      const meilleur = (x, y) => { const i = x.score.findIndex((v, k) => v !== y.score[k]); return i >= 0 && x.score[i] < y.score[i]; };
      ordres.forEach(o => { const r = remplir(o); if (!best || meilleur(r, best)) best = r; });
      const rooms = best.rooms; best.manques.forEach(m => sansPlace.push(m));
      // places fixées une fois pour toute la semaine (même salle, même place chaque matin / chaque après-midi)…
      rooms.filter(r => r.parts.length).forEach(r => {
        const V = { salleId: r.id, a0: 0, a1: 1, parts: r.parts.map(ch => ({ epId: ch.epId, classe: ch.classe, a0: 0, a1: 1, n: ch.n, etus: ch.etus, cote: ch.cote })) };
        placer(V, prm); const siege = {}; V.places.forEach(p => { siege[cleE(p, p)] = p.s; });
        // … puis un groupe par jour : seuls les écrits du jour (et donc les surveillants) changent
        for (let jj = 0; jj < s.nbJours; jj++) {
          const parts = [].concat(...r.parts.map(ch => ch.u.its.filter(it => it.jour === jj).map(it => ({ epId: it.e.id, classe: it.e.classe, matiere: it.e.matiere, a0: it.a0, a1: it.a1, n: ch.n, etus: ch.etus, cote: ch.cote })))).sort((a, b) => a.a0 - b.a0);
          if (!parts.length) continue;
          const places = [], restants = [];
          parts.forEach(p => p.etus.forEach(e => { const st = siege[cleE(e, p)], x = { id: e.id, nom: e.nom, classe: p.classe, epId: p.epId }; if (st == null) restants.push(x); else places.push(Object.assign({ s: st }, x)); }));
          const g = { id: uid('G'), jour: jj, salleId: r.id, a0: Math.min(...parts.map(p => p.a0)), a1: Math.max(...parts.map(p => p.a1)), parts, surv: [], places, restants };
          g.nonPlaces = new Set(restants.map(e => cleE(e, e))).size; g.pic = nbEtus(g); groupes.push(g);
          parts.forEach(p => { delete p.etus; });
        }
      });
    });
  }
  // surveillants : on garde en priorité ceux qui surveillaient déjà ces épreuves dans cette salle
  const initial = new Set(); items.forEach(it => it.e.salles.forEach(sa => sa.surv.forEach(x => initial.add(x))));
  const libreSurv = (sid, g) => { const v = surv(sid); return v && dispoOk(v, g.jour, g.a0, g.a1) && !occupe.some(o => o.sid === sid && o.jour === g.jour && ov(o.a0, o.a1, g.a0, g.a1)); };
  groupes.slice().sort((a, b) => pic(b.parts, b.a0, b.a1) - pic(a.parts, a.a0, a.a1)).forEach(g => {
    g.pic = nbEtus(g);
    const besoin = 1;   // règle HECG : un surveillant par salle
    const eps = g.parts.map(p => s.epreuves.find(e => e.id === p.epId));
    // uniquement les surveillants affectés dans les emplois du temps (ceux de ces épreuves d'abord), selon leurs disponibilités
    const ordre = [].concat(...eps.map(e => (e.salles.find(sa => sa.id === g.salleId) || { surv: [] }).surv), ...eps.map(e => [].concat(...e.salles.map(sa => sa.surv))), [...initial]);
    // plus d'affectation automatique : le choix se fait salle par salle parmi les surveillants libres (vSurvG)
    void ordre; void libreSurv;
    g.manque = besoin - g.surv.length;
  });
  groupes.sort((a, b) => a.jour - b.jour || a.a0 - b.a0 || salle(a.salleId).num.localeCompare(salle(b.salleId).num, 'fr', { numeric: true }));
  // bilan avant / après
  const avant = { salles: 0, hSalle: 0, hSurv: 0 }, apres = { salles: groupes.length, hSalle: 0, hSurv: 0 };
  items.forEach(it => it.e.salles.forEach(sa => { avant.salles++; avant.hSalle += it.a1 - it.a0; avant.hSurv += (it.a1 - it.a0) * sa.surv.length; }));
  groupes.forEach(g => { apres.hSalle += g.a1 - g.a0; apres.hSurv += (g.a1 - g.a0) * g.surv.length; });
  const gardes = new Set([].concat(...groupes.map(g => g.surv)));
  return { params: prm, date: new Date().toISOString(), epIds: items.map(i => i.e.id), groupes: groupes.map(g => ({ id: g.id, jour: g.jour, salleId: g.salleId, a0: g.a0, a1: g.a1, pic: g.pic, surv: g.surv, manque: g.manque, nonPlaces: g.nonPlaces, restants: g.restants || [],
    parts: g.parts.map(p => Object.assign({ epId: p.epId, classe: p.classe, matiere: p.matiere, a0: p.a0, a1: p.a1, n: p.n }, B ? { cote: p.cote } : {})), places: g.places })),
    liberes: [...initial].filter(x => !gardes.has(x)), avant, apres, sansPlace };
}
function vOptim() {
  const s = S(), pre = s.statut !== 'terminee';
  let verrou = '';
  if (pre) {
    const { L } = bloquants();
    verrou = `<div class="ex-card" style="max-width:1000px"><h3>🔒 Optimisation définitive verrouillée — pré-audit disponible</h3><p style="font-size:13px;line-height:1.7">L'application de l'optimisation et les plans de classe se débloquent lorsque la semaine est <b>terminée</b>. En attendant, le <b>pré-audit</b> ci-dessous calcule la meilleure répartition des salles sur le planning actuel, sans rien modifier ni valider : il montre les salles et surveillants qu'on pourrait libérer et les épreuves encore sans place.</p>
      <ul style="font-size:13px;line-height:1.8;margin:8px 0;padding-left:18px"><li>${s.epreuves.length ? '✅' : '⬜'} ${s.epreuves.length} épreuve(s) planifiée(s)</li><li>${L.length ? '⬜' : '✅'} ${L.length ? L.length + ' point(s) bloquant(s) à corriger avant de terminer (voir la vue globale)' : 'Aucun point bloquant'}</li></ul>
      ${X.ecriture ? `<button class="ex-b" style="color:#047857" onclick="EXSIM.terminer()">✅ Terminer la semaine</button>` : ''}</div>`;
  }
  const P = X.prmOptim = X.prmOptim || { salles: s.salles.map(x => x.id), classes: s.classes.map(c => c.classe), ratio: +s.ratio || 25, melanger: true, unSurDeux: true, binome: true, max2: true };
  const ro = !X.ecriture && !pre;
  const choix = verrou + (s.optim ? '' : `<div class="ex-card"><h3>${pre ? '🔍 Pré-audit des salles — périmètre (toute la semaine)' : 'Périmètre de l’optimisation (toute la semaine)'}</h3>
    <div style="display:grid;grid-template-columns:1fr 1fr;gap:28px">
      <div><label class="l">Salles à optimiser</label>${s.salles.map(x => `<label style="display:flex;gap:6px;align-items:center;font-size:12.5px;margin:3px 0"><input type="checkbox" style="width:auto" ${P.salles.includes(x.id) ? 'checked' : ''} onchange="EXSIM.prm('salles','${esc(x.id)}',this.checked)"> Salle ${esc(x.num)} <span class="text-gray-400">· ${capSalle(x.id)} pl.</span></label>`).join('')}</div>
      <div><label class="l">Classes à optimiser <span class="text-gray-400" style="font-weight:400;text-transform:none">— décochée = 🔒 figée dans ses salles actuelles</span></label>${s.classes.map(c => `<label style="display:flex;gap:6px;align-items:center;font-size:12.5px;margin:3px 0"><input type="checkbox" style="width:auto" ${P.classes.includes(c.classe) ? 'checked' : ''} onchange="EXSIM.prm('classes','${esc(c.classe)}',this.checked)"><span class="ex-dot" style="background:${couleur(c.classe)}"></span> ${esc(c.classe)} <span class="text-gray-400">· ${effectif(c.classe)}</span>${P.classes.includes(c.classe) ? '' : ' <b style="color:#b45309">🔒 figée</b>'}</label>`).join('')}</div></div>
    <label class="l">Stratégie</label><div class="flex gap-2 flex-wrap">
      <button class="ex-b sm ${P.binome ? 'vio' : ''}" onclick="EXSIM.prm('binome',null,true)">🪑🪑 Bureaux de 2 — 2 épreuves max par salle, jamais la même épreuve côte à côte</button>
      <button class="ex-b sm ${P.binome ? '' : 'vio'}" onclick="EXSIM.prm('binome',null,false)">Classique</button></div>
    ${P.binome ? `<p class="text-xs text-gray-500 mt-1">Chaque bureau de 2 accueille un étudiant de chaque épreuve (gauche / droite) : deux voisins ne sont jamais de la même classe ni de la même année (ex. un DCG 2 à côté d'un DCG 3, jamais BTS CG 1A à côté de BTS CG 1B). Une épreuve seule dans une salle = un étudiant par bureau.</p>` : `<label style="display:flex;gap:6px;align-items:center;font-size:12.5px;font-weight:600;margin-top:6px"><input type="checkbox" style="width:auto" ${P.max2 ? 'checked' : ''} onchange="EXSIM.prm('max2',null,this.checked)"> 2 épreuves différentes au plus par salle</label>`}
    <div class="flex flex-wrap gap-4 items-center mt-3" style="font-size:12.5px;font-weight:600">
      <label style="display:flex;gap:6px;align-items:center"><input type="checkbox" style="width:auto" ${P.melanger ? 'checked' : ''} onchange="EXSIM.prm('melanger',null,this.checked)"> Regrouper plusieurs classes dans une même salle (mélange nominatif)</label>
      ${P.binome ? '' : `<label style="display:flex;gap:6px;align-items:center"><input type="checkbox" style="width:auto" ${P.unSurDeux ? 'checked' : ''} onchange="EXSIM.prm('unSurDeux',null,this.checked)"> Une place sur deux quand la salle le permet</label>`}
      <span class="text-xs text-gray-500">Encadrement : 1 surveillant par salle</span></div>
    <p class="text-xs text-gray-500 mt-2">👁 Surveillants : uniquement ceux déjà affectés dans les emplois du temps, selon leurs disponibilités (en priorité celui de l'épreuve). 🗣 Les oraux ne sont ni optimisés ni placés : ils gardent leurs salles et leurs surveillants.</p>
    <p class="text-xs text-gray-400 mt-2">Seules les épreuves dont la classe et toutes les salles sont cochées sont optimisées ; les autres restent telles quelles et leurs salles restent bloquées sur leurs créneaux. Les étudiants d'une classe ne sont jamais mis côte à côte quand une autre classe partage la salle.</p>
    ${pre ? '<p class="text-xs text-gray-500 mt-2">Pré-audit : les épreuves sans salle sont aussi prises en compte (on leur cherche une salle libre). Rien n’est enregistré.</p>' : ''}
    ${ro ? '' : `<button class="ex-b vio mt-3" onclick="EXSIM.calculer()">${pre ? '🔍 Lancer le pré-audit' : '✨ Calculer l’optimisation'}</button>`}</div>`);
  const R = s.optim || X.prop;
  if (!R) return choix;
  const H = m => (m / 60).toFixed(1).replace('.', ',') + ' h';
  const nomStrat = x => x && x.params && x.params.binome ? 'Bureaux de 2' : 'Classique';
  const comp = !s.optim && X.propAlt ? `<div class="ex-warn" style="background:#f5f3ff;border-color:#c4b5fd;color:#4c1d95">⚖ <b>Comparatif</b> — ${[R, X.propAlt].map(x => `<b>${nomStrat(x)}</b> : ${x.apres.salles} salle(s)·créneau(x), ${H(x.apres.hSurv)} de surveillance, ${x.liberes.length} surveillant(s) libéré(s)${x.sansPlace.length ? `, <span style="color:#b91c1c">${x.sansPlace.length} manque(s) de place</span>` : ''}`).join(' · ')}
    <button class="ex-b sm" style="margin-left:8px" onclick="EXSIM.basculerProp()">Voir la proposition « ${nomStrat(X.propAlt)} »</button></div>` : '';
  const kpi = comp + `<div class="ex-kpi"><div><b>${R.avant.salles} → ${R.apres.salles}</b><span>salles·créneaux</span></div><div><b>${H(R.avant.hSalle)} → ${H(R.apres.hSalle)}</b><span>heures de salle occupées</span></div>
    <div><b>${H(R.avant.hSurv)} → ${H(R.apres.hSurv)}</b><span>heures de surveillance</span></div>${aPourvoir0(R) ? `<div><b style="color:#b45309">${aPourvoir0(R)}</b><span>salle(s)·jour à pourvoir en surveillant</span></div>` : `<div><b>${R.liberes.length}</b><span>surveillant(s) entièrement libéré(s)</span></div>`}</div>`;
  const aPourvoir = R.groupes.filter(g => !(g.surv || []).length || trousG(g).length).length;
  const alertes = [].concat(R.sansPlace, aPourvoir ? [`👁 ${aPourvoir} salle(s)·jour sans surveillance complète : choisissez les surveillants dans « 🪑 Plans salle par salle » (volet 👁 Surveillants de chaque salle), parmi les surveillants libres proposés.`] : [], R.groupes.filter(g => g.nonPlaces > 0).map(g => `Salle ${salle(g.salleId).num} ${libJour(g.jour)} : ${g.nonPlaces} étudiant(s) sans place sur le plan`));
  const oV = X.oVue || 'tableau';
  const bascule = vBurRappel() + `<div class="flex gap-2 flex-wrap items-center mb-3"><span class="text-xs font-black uppercase text-gray-400">Affichage</span>${[['tableau', 'Détail par salle'], ['plans', '🪑 Plans salle par salle'], ['cj', '📅 Semaine : classes × jours'], ['jc', '📅 Semaine : jours × classes']].map(([k, l]) => `<button class="ex-b sm ${oV === k ? 'vio' : ''}" onclick="EXSIM.oVue('${k}')">${l}</button>`).join('')}
    ${oV === 'cj' || oV === 'jc' ? `<span style="flex:1"></span><button class="ex-b sm" onclick="EXSIM.exportGrille('${oV}','xlsx',true)">⬇ Excel</button><button class="ex-b sm ora" onclick="EXSIM.exportGrille('${oV}','pdf',true)">⬇ PDF</button>` : ''}</div>`;
  const tableau0 = `<table class="ex-tbl"><thead><tr><th>Jour</th><th>Horaires</th><th>Salle</th><th>Classes regroupées</th><th>Occupation</th><th>Surveillants</th><th></th></tr></thead><tbody>${R.groupes.map((g, k) => `<tr>
    <td>${esc(libJour(g.jour))}</td><td>${m2h(g.a0)}–${m2h(g.a1)}</td><td><b>Salle ${esc(salle(g.salleId).num)}</b></td>
    <td>${g.parts.map(p => `<span class="ex-dot" style="display:inline-block;background:${couleur(p.classe)}"></span> ${esc(p.classe)} (${p.n}) · ${esc(p.matiere || '')} <span class="text-gray-400">${m2h(p.a0)}–${m2h(p.a1)}${p.cote != null ? (p.cote ? ' · place droite' : ' · place gauche') : ''}</span>${!s.optim && !ro ? ` <button class="ex-b sm" style="padding:0 6px" title="Figer cette classe dans ses salles actuelles et recalculer" onclick="EXSIM.figer('${esc(p.classe)}')">🔒</button>` : ''}`).join('<br>')}
      ${!s.optim && !ro ? `<br><select style="margin-top:4px;height:28px;font-size:11.5px;max-width:220px" onchange="if(this.value)EXSIM.deplacerGroupe(${k},this.value)"><option value="">↔ Changer de salle…</option>${s.salles.filter(x => x.id !== g.salleId).map(x => `<option value="${esc(x.id)}">Salle ${esc(x.num)} · ${capSalle(x.id)} pl.</option>`).join('')}</select>` : ''}</td>
    <td>${g.pic} / ${capSalle(g.salleId)}</td><td>${g.surv.map(x => esc((surv(x) || { nom: '?' }).nom)).join(', ')}${g.manque > 0 ? ` <b style="color:#dc2626">(manque ${g.manque})</b>` : ''}</td>
    <td><button class="ex-b sm" onclick="EXSIM.voirPlan(${k})">🪑 Plan</button></td></tr>`).join('')}</tbody></table>`;
  const tableau = bascule + (oV === 'tableau' ? tableau0 : oV === 'plans' ? plansTous(R) : `<p class="text-xs text-gray-500 mb-2">Vue d'ensemble de la semaine ${s.optim ? 'après optimisation' : 'selon le pré-audit (non appliqué)'} : chaque case indique la matière et les horaires (salles et surveillants : voir le détail par salle et les plans).</p>` + vGrille(oV, R));
  if (!s.optim) return choix + `<div class="ex-card" style="border-color:#6d28d9"><h3 style="color:#6d28d9">${pre ? '🔍 Résultat du pré-audit <span class="normal-case font-semibold text-gray-400">— simulation non appliquée, calculée sur le planning actuel</span>' : 'Proposition d’optimisation'}</h3>${kpi}
    ${alertes.length ? `<div class="ex-err">${alertes.map(esc).join('<br>')}</div>` : ''}
    ${R.liberes.length ? `<p class="text-sm mb-2"><b>Surveillants libérés :</b> ${R.liberes.map(x => esc((surv(x) || { nom: x }).nom)).join(', ')}</p>` : ''}${tableau}
    ${pre ? `<div class="flex gap-2 mt-3 items-center flex-wrap"><button class="ex-b" onclick="EXSIM.abandonProp()">Effacer le pré-audit</button><span class="text-xs text-gray-500">Pour appliquer cette répartition et générer les plans de classe : terminez la semaine, puis relancez le calcul.</span></div>`
      : ro ? '' : `<div class="flex gap-2 mt-3"><button class="ex-b vio" onclick="EXSIM.appliquer()">✔ Appliquer et générer les plans de classe</button><button class="ex-b" onclick="EXSIM.abandonProp()">Abandonner</button></div>`}</div>`;
  const pl = '';
  return `<div class="ex-card" style="border-color:#6d28d9"><h3 style="color:#6d28d9">✨ Optimisation appliquée <span class="normal-case font-semibold text-gray-400">— le ${esc(new Date(s.optim.date).toLocaleString('fr-FR'))}</span></h3>${kpi}
    ${alertes.length ? `<div class="ex-err">${alertes.map(esc).join('<br>')}</div>` : ''}
    <div class="ex-sect"><button class="ex-b ora" onclick="EXSIM.pdfPlans()">⬇ Plans de classe (PDF)</button><button class="ex-b ora" onclick="EXSIM.burVoir()">🏷️ Étiquettes (par salle ou de A à Z)</button><button class="ex-b" onclick="EXSIM.pdfRepartition()">⬇ Répartition nominative (PDF)</button><button class="ex-b" onclick="EXSIM.pdfEmargement()">⬇ Émargement par salle (PDF)</button><button class="ex-b ora" onclick="EXSIM.pdfEmargEpreuves()">✍ Toutes les feuilles d'émargement — par jour, salle, épreuve (PDF)</button><button class="ex-b" onclick="EXSIM.exportExcel()">⬇ Tout en Excel</button>
      ${ro ? '' : '<span style="flex:1"></span><button class="ex-b red" onclick="EXSIM.retirerOptim()">Retirer l\'optimisation</button>'}</div>${tableau}</div>${pl}`;
}
const perdreRetouches = () => !X.prop || !(X.propModif || (S().preaudit && S().preaudit.prop)) || confirm('Le pré-audit actuel et toutes ses retouches (déplacements, salles, surveillants…) seront remplacés. Continuer ?');
function prm(k, v, on) {
  const P = X.prmOptim; if (!perdreRetouches()) { rendreCorps(); return; }
  if (k === 'salles' || k === 'classes') { P[k] = P[k].filter(x => x !== v); if (on) P[k].push(v); } else P[k] = on;
  X.prop = null; X.propAlt = null; X.propModif = false; modifie(); rendreCorps();
}
function calculer(force) {
  const P = X.prmOptim; if (!force && !perdreRetouches()) return; if (!P.salles.length || !P.classes.length) { msg('Cochez au moins une salle et une classe.', false); return; }
  X.prop = optimiser(JSON.parse(JSON.stringify(P)));
  X.propAlt = optimiser(JSON.parse(JSON.stringify(Object.assign({}, P, { binome: !P.binome, max2: true }))));   // proposition de comparaison
  if (!X.prop.groupes.length) msg('Aucune épreuve dans ce périmètre.', false);
  X.propModif = false; modifie(); rendreCorps();
}
function oVue(v) { X.oVue = v; rendreCorps(); }
function basculerProp() { if (!X.propAlt) return; [X.prop, X.propAlt] = [X.propAlt, X.prop]; X.prmOptim.binome = !!X.prop.params.binome; modifie(); rendreCorps(); }
function figer(classe) { const P = X.prmOptim; P.classes = P.classes.filter(c => c !== classe); if (!perdreRetouches()) return; msg(`${classe} figée dans ses salles actuelles — recalcul.`); calculer(true); }
// Ajustement manuel : déplacer un groupe de la proposition vers une autre salle (contrôles : salle libre, capacité, côtés des bureaux)
function deplacerGroupe(k, id) {   // la salle change pour toute la semaine (même demi-journée)
  const R = X.prop, g0 = R && R.groupes[k]; if (!g0) return;
  const lib = 'Salle ' + salle(id).num, d = demiG(g0), G = R.groupes.filter(h => h.salleId === g0.salleId && demiG(h) === d);
  for (const g of G) {
    if (R.groupes.some(h => !G.includes(h) && h.jour === g.jour && h.salleId === id && demiG(h) === d)) { msg(`${lib} : déjà utilisée ${libJour(g.jour)} ${d === 'matin' ? 'matin' : 'après-midi'}.`, false); rendreCorps(); return; }
    if (S().epreuves.some(e => !R.epIds.includes(e.id) && e.jour === g.jour && e.salles.some(sa => sa.id === id) && ov(h2m(e.debut), h2m(e.fin), g.a0, g.a1))) { msg(`${lib} : occupée par une épreuve figée ${libJour(g.jour)}.`, false); rendreCorps(); return; }
  }
  const n = new Set([].concat(...G.map(g => (g.places || []).concat(g.restants || []).map(p => cleE(p, p))))).size;
  if (n > capSalle(id)) { msg(`${lib} : pas assez de places (${n} étudiants pour ${capSalle(id)}).`, false); rendreCorps(); return; }
  G.forEach(g => { g.salleId = id; }); replacerSemaine(R, id, d);
  propTouchee(); msg(`Salle ${salle(id).num} : groupe déplacé pour toute la semaine ✓ — pensez à enregistrer.`); rendreCorps();
}
// replace les étudiants d'un groupe (salle ou disposition changée) sans perdre les noms non placés
function replacer(g, prm) {
  g.parts.forEach(p => { const L = (g.places || []).concat(g.restants || []).filter(x => x.epId === p.epId).map(x => ({ id: x.id, nom: x.nom })); while (L.length < p.n) L.push({ id: '', nom: 'Étudiant ' + (L.length + 1) }); p.etus = L.slice(0, Math.max(p.n, 0)); });
  placer(g, prm || {}); g.parts.forEach(p => { delete p.etus; });
}
function abandonProp() { if (X.prop && !confirm('Effacer le pré-audit et toutes ses retouches ?')) return; X.prop = null; X.propAlt = null; X.propModif = false; modifie(); rendreCorps(); }
async function appliquer() {
  if (!X.prop || S().statut !== 'terminee') return; S().optim = X.prop; X.prop = null; X.propAlt = null; X.dirty = true; srcPlan('optim');
  if (!(await enregistrer())) { S().optim = null; rendreCorps(); return; }
  X.etatVersion = 'optim'; rendre();
}
async function retirerOptim() {
  if (!confirm('Retirer l\'optimisation et les plans de classe ? Les emplois du temps des classes ne changent pas.')) return;
  const o = S().optim; S().optim = null; X.planSel = null; X.dirty = true;
  if (!(await enregistrer())) S().optim = o;
  rendre();
}
function planHtml(g, echelle, kg) {
  const G = sieges(g.salleId), occ = {}; (g.places || []).forEach((p, idx) => { const o = (occ[p.s] = occ[p.s] || []); if (!o.some(q => cleE(q, q) === cleE(p, p))) o.push(Object.assign({ idx }, p)); });
  const ttTxt = p => g.merged ? '+1/3 temps' : (g.places || []).filter(q => cleE(q, q) === cleE(p, p)).map(q => { const P = g.parts.find(x => x.epId === q.epId) || g, h = heuresTT(P.a0, P.a1); return m2h(h[0]) + '–' + m2h(h[1]); }).filter((v, i, a) => a.indexOf(v) === i).join(' / ');
  const dnd = kg != null && X.ecriture, bad = new Set(alertesPlan(g).seats), men = dnd && vueEDT() && !g.merged;
  const k = echelle || Math.min(1, 1000 / G.W);
  const court = n => esc(nomCourt(n));
  const pt = p => g.parts.find(q => q.epId === p.epId) || { a0: g.a0, a1: g.a1 };
  const D = bureaux(g.salleId).desks.filter(d => d.length >= 2 && d.every(i => G.L[i]));
  const cadres = D.map(d => { const S2 = d.map(i => G.L[i]), x0 = Math.min(...S2.map(a => a.x)) - 4, y0 = Math.min(...S2.map(a => a.y)) - 4, x1 = Math.max(...S2.map(a => a.x + a.w)) + 4, y1 = Math.max(...S2.map(a => a.y + a.h)) + 4;
    return `<div style="position:absolute;left:${x0 * k}px;top:${y0 * k}px;width:${(x1 - x0) * k}px;height:${(y1 - y0) * k}px;border:2px solid #94a3b8;border-radius:8px;background:#f1f5f9"></div>`; }).join('');
  let suppr = '';
  const RS = rangsSalle(g.salleId);
  if (X.ecriture && RS && X.dispoOuv === g.salleId) { let j = 0; const DK = bureaux(g.salleId).desks;
    RS.forEach((r, ri) => r.forEach((_, bi) => { const d = DK[j++], a = d && G.L[d[d.length - 1]]; if (!a) return;
      suppr += `<button title="Retirer ce bureau" onclick="EXSIM.dDeskDel('${esc(g.salleId)}',${ri},${bi})" style="position:absolute;left:${(a.x + a.w - 6) * k}px;top:${(a.y - 12) * k}px;width:18px;height:18px;border-radius:50%;border:none;background:#dc2626;color:#fff;font-size:11px;line-height:18px;padding:0;cursor:pointer;z-index:3">✕</button>`; })); }
  const movP = X.ecriture && G.prof && !G.plan, sv = (g.surv || []).map(x => (surv(x) || { nom: '?' }).nom + (g.cren && g.cren[x] ? ' (' + g.cren[x][0] + '–' + g.cren[x][1] + ')' : ''));
  const prof = G.prof ? `<div ${movP ? `draggable="true" ondragstart="EXSIM.profDrag(event,'${esc(g.salleId)}')" title="Glisser pour déplacer le bureau du professeur"` : ''} style="position:absolute;left:${G.prof.x * k}px;top:${G.prof.y * k}px;width:${G.prof.w * k}px;height:${G.prof.h * k}px;border:2px solid #1A4E8A;border-radius:8px;background:#eff6ff;font-size:${Math.max(8, 10.5 * k)}px;line-height:1.25;padding:3px 6px;overflow:hidden;${movP ? 'cursor:grab;' : ''}text-align:center">
      <b style="color:#1A4E8A">🧑‍🏫 Bureau du surveillant</b><br>${sv.length ? `<b>${sv.map(esc).join(' · ')}</b>` : `<span style="color:#94a3b8">${g.parts && g.parts.length ? 'aucun surveillant affecté' : 'surveillant affecté ici'}</span>`}</div>` : '';
  return `<div class="ex-plan" style="width:${G.W * k}px;height:${G.H * k}px" ${movP ? `ondragover="event.preventDefault()" ondrop="EXSIM.profDrop(event,'${esc(g.salleId)}')"` : ''}><div style="position:absolute;left:50%;top:4px;transform:translateX(-50%);font-size:10px;font-weight:800;letter-spacing:.12em;color:#94a3b8">TABLEAU</div>${cadres}${prof}${suppr}
    ${G.L.map((st, i) => { const o = occ[i] || [], c = o.length ? couleur(o[0].classe) : '#cbd5e1';
      return `<div class="ex-seat ${X.focClasse && o.length && !o.some(p => p.classe === X.focClasse) ? 'autre' : ''} ${o.length ? '' : 'vide'} ${bad.has(i) ? 'bad' : ''} ${o.some(estTT) ? 'tt' : ''}" style="left:${st.x * k}px;top:${st.y * k}px;width:${st.w * k}px;height:${st.h * k}px;border-left-color:${c}${men ? ';cursor:pointer' : ''}"
        ${men ? `onclick="EXSIM.siegeMenu(event,${kg},${i})" title="${o.length ? 'Cliquer : échanger, déplacer, absent, tiers temps' : 'Place libre — cliquer pour y ajouter un étudiant'}"` : ''} ${dnd ? `ondragover="event.preventDefault();this.classList.add('dropok')" ondragleave="this.classList.remove('dropok')" ondrop="EXSIM.pDrop(event,${kg},${i})"` : ''}><i>${i + 1}</i>${men && !o.length ? ' <span style="color:#94a3b8;font-weight:800">＋</span>' : ''} ${o.map(p => `<span ${dnd ? `draggable="true" ondragstart="EXSIM.pDrag(event,${kg},${p.idx})" style="cursor:grab" title="Cliquer : absent / tiers temps — glisser : changer de place"` : X.ecriture ? 'style="cursor:pointer" title="Cliquer : absent / tiers temps"' : ''} ${men ? `onclick="EXSIM.siegeMenu(event,${kg},${i})"` : X.ecriture ? `onclick="EXSIM.etuMenu(event,'${esc(p.id || '')}','${esc(p.classe)}','${esc(p.nom).replace(/&#39;/g, '')}')"` : ''}><b>${court(p.nom)}</b>${estTT(p) ? ' <b class="ex-tt">TT</b>' : ''}<br><span style="color:#64748b">${esc(p.classe)}</span>${estTT(p) ? `<br><span style="color:#854d0e;font-weight:700">${ttTxt(p)}</span>` : ''}</span>`).join('<br>')}</div>`; }).join('')}</div>`;
}
function nomCourt(n) { const t = nomTri(n).split(' '), w = String(n || '').trim().split(/\s+/), up = w.filter(x => /[A-ZÀ-Þ]/.test(x) && x === x.toUpperCase()); const pre = w.filter(x => !up.includes(x)); return (up.join(' ') || t[0]) + (pre.length ? ' ' + pre[0].charAt(0) + '.' : ''); }
function legendeGroupe(g) {   // une classe n'apparaît qu'une fois, avec tous ses créneaux de la demi-journée
  const C = {}; g.parts.slice().sort((a, b) => a.a0 - b.a0).forEach(p => (C[p.classe] = C[p.classe] || []).push(p));
  return Object.keys(C).map(c => { const n = uniqEtus((g.places || []).concat(g.restants || []).filter(p => p.classe === c)).length;
    return `<span class="ex-chip"><span class="ex-dot" style="background:${couleur(c)}"></span><b>${esc(c)}</b> · ${n} étu.${g.merged ? '' : ' · ' + C[c].map(p => `${esc(p.matiere || 'Épreuve')} ${m2h(p.a0)}–${m2h(p.a1)}`).join(' · ')}</span>`; }).join(' ');
}
const creneauxEtu = (g, p) => (g.places || []).concat(g.restants || []).filter(q => cleE(q, q) === cleE(p, p)).map(q => { const P = g.parts.find(x => x.epId === q.epId) || g; return horaires(q, P.a0, P.a1); }).filter((v, i, a) => a.indexOf(v) === i).join(' · ');
// Contrôles d'un plan : voisins de bureau même épreuve / même année (bureaux de 2), plus de 2 épreuves en même temps
function alertesPlan(g) {
  const txt = [], seats = [], pt0 = epId => g.parts.find(p => p.epId === epId) || { a0: g.a0, a1: g.a1 }, pt = x => pt0(typeof x === 'string' ? x : x.epId);
  if (g.parts.some(p => p.cote != null) || rangsSalle(g.salleId)) bureaux(g.salleId).desks.forEach((d, n) => {
    for (let q = 0; q + 1 < d.length; q++) {
      const A = (g.places || []).filter(p => p.s === d[q]), B = (g.places || []).filter(p => p.s === d[q + 1]);
      A.forEach(a => B.forEach(b => { const x = pt(a.epId), y = pt(b.epId); if (!ov(x.a0, x.a1, y.a0, y.a1)) return;
        if (vueEDT() && a.epId === b.epId) return;   // onglet Plans de classe : pas encore optimisé, voisins d'une même épreuve normaux
        if (a.epId === b.epId || niveau(a.classe) === niveau(b.classe)) { txt.push(`Bureau ${n + 1} (places ${d[q] + 1}-${d[q + 1] + 1}) : ${nomCourt(a.nom)} et ${nomCourt(b.nom)} ${a.epId === b.epId ? 'passent la même épreuve' : 'sont de la même année'} côte à côte`); seats.push(d[q], d[q + 1]); } }));
    }
  });
  const t = g.merged ? [] : [...new Set(g.parts.map(p => p.a0))].filter(x => g.parts.filter(p => p.a0 <= x && x < p.a1).length > 2);
  if (g.merged && new Set(g.parts.map(p => p.classe)).size > 2) txt.push(`Plus de 2 classes dans la salle (${[...new Set(g.parts.map(p => p.classe))].join(', ')})`);
  if (t.length) txt.push(`Plus de 2 épreuves en même temps dans la salle (à partir de ${m2h(t[0])})`);
  (g.merged ? [] : (g.places || []).filter(estTT)).forEach(p => { const P = pt(p), h = heuresTT(P.a0, P.a1), z = h[0] < P.a0 ? [h[0], P.a0] : [P.a1, h[1]];
    txt.push(`⏱ ${nomCourt(p.nom)} (TT) : ${m2h(h[0])}–${m2h(h[1])} — la salle et le surveillant doivent rester de ${m2h(z[0])} à ${m2h(z[1])}`);
    const autres = grpSrc().filter(x => x !== g && x.jour === g.jour && ov(x.a0, x.a1, z[0], z[1]));
    if (autres.some(x => x.salleId === g.salleId)) { txt.push(`⛔ Salle ${salle(g.salleId).num} réutilisée pendant le tiers temps de ${nomCourt(p.nom)}`); seats.push(p.s); }
    (g.surv || []).forEach(sid => { if (autres.some(x => (x.surv || []).includes(sid))) txt.push(`⛔ ${(surv(sid) || { nom: '?' }).nom} surveille une autre salle pendant le tiers temps de ${nomCourt(p.nom)}`); }); });
  const parPlace = {}; (g.places || []).forEach(p => { const k = cleE(p, p); (parPlace[p.s] = parPlace[p.s] || new Set()).add(k); });
  Object.keys(parPlace).filter(st => parPlace[st].size > 1).forEach(st => { txt.push(`⛔ Place ${+st + 1} : ${parPlace[st].size} étudiants sur la même place dans la demi-journée`); seats.push(+st); });
  if (g.nonPlaces > 0) txt.push(`${g.nonPlaces} étudiant(s) sans place avec cette disposition : ${(g.restants || []).map(e => nomCourt(e.nom)).join(', ')}`);
  if (!g.merged) (g.surv || []).forEach(sid => { const v = surv(sid); if (v && !dispoOk(v, g.jour, ...fenG(g, sid))) txt.push(`⛔ ${v.nom} est positionné ici mais indisponible ${libJour(g.jour)} ${(w => m2h(w[0]) + '–' + m2h(w[1]))(fenG(g, sid))} (${dispoTexte(v, g.jour)}) — à remplacer`); });
  const cap = capSalle(g.salleId); if (g.pic > cap) txt.push(`Capacité dépassée — salle ${salle(g.salleId).num} : ${g.pic} étudiants pour ${cap} places (${[...new Set(g.parts.map(p => p.classe))].map(c => c + ' ' + uniqEtus((g.places || []).concat(g.restants || []).filter(p => p.classe === c)).length).join(' + ')}), soit ${g.pic - cap} de trop`);
  return { txt, seats };
}
// Glisser-déposer d'étudiants entre places / salles (proposition ou optimisation appliquée)
function pDrag(ev, k, i) { ev.dataTransfer.setData('text/plain', k + '|' + i); ev.dataTransfer.effectAllowed = 'move'; }
// déplace un étudiant (tous ses écrits du groupe) de gA vers la place « seat » de gB ; l'occupant éventuel prend son ancienne place
function bougerEtu(gA, gB, kA, seat) {
  const A = gA.places.filter(p => cleE(p, p) === kA); if (!A.length) return null;
  const ancien = A[0].s, Bq = gB.places.find(q => q.s === seat && cleE(q, q) !== kA), kB = Bq && cleE(Bq, Bq), B = kB ? gB.places.filter(q => cleE(q, q) === kB) : [];
  const partDe = (g, pl) => g.parts.find(p => p.epId === pl.epId);
  const deplacer = (pl, g1, g2, s2) => {
    if (g1 !== g2) {
      const pa = partDe(g1, pl); let pb = partDe(g2, pl);
      if (!pb) { pb = Object.assign({}, pa, { n: 0 }); delete pb.etus; g2.parts.push(pb); }
      const d = bureaux(g2.salleId).desks.find(x => x.includes(s2)); if (pb.cote != null && d && d.length === 2) pb.cote = d.indexOf(s2);
      pa.n--; pb.n++; if (pa.n <= 0) g1.parts.splice(g1.parts.indexOf(pa), 1);
      g1.places.splice(g1.places.indexOf(pl), 1); g2.places.push(pl);
    }
    pl.s = s2;
  };
  A.forEach(pl => deplacer(pl, gA, gB, seat)); B.forEach(pl => deplacer(pl, gB, gA, ancien));
  [gA, gB].forEach(g => { if (g.parts.length) { g.a0 = Math.min(...g.parts.map(p => p.a0)); g.a1 = Math.max(...g.parts.map(p => p.a1)); g.pic = nbEtus(g); } });
  return Bq || {};
}
function pDrop(ev, k2, seat) {
  ev.preventDefault(); if (!X.ecriture) return;
  if (String(ev.dataTransfer.getData('text/plain')).startsWith('prof|')) return;   // bureau du prof : géré par la salle (profDrop)
  ev.stopPropagation();
  const d0 = String(ev.dataTransfer.getData('text/plain')).split('|'), GG = grpSrc(), R0 = S().optim || X.prop;
  if (vueEDT()) {   // onglet Plans de classe : la retouche est mémorisée (salle + place) et le plan recalculé depuis l'emploi du temps
    const a = GG[+d0[0]], b = GG[k2], P1 = a && a.places[+d0[1]]; if (!P1 || !b) return;
    edtDeplacer(a, P1, b, seat); return;
  }
  let g1, g2, P;
  if (d0[0][0] === 'm') {   // vue fusionnée (semaine) : on agit sur un jour où l'étudiant est présent, puis report sur les autres jours
    const m1 = X.mergeG[+d0[0].slice(1)], P0 = m1 && m1.places[+d0[1]], m2 = X.mergeG[+String(k2).slice(1)]; if (!P0 || !m2) return;
    const kP = cleE(P0, P0); g1 = GG.find(g => demiG(g) === m1.demi && g.salleId === m1.salleId && g.places.some(p => cleE(p, p) === kP)); if (!g1) return;
    P = g1.places.find(p => cleE(p, p) === kP);
    g2 = GG.find(g => g.jour === g1.jour && demiG(g) === m2.demi && g.salleId === m2.salleId);
    if (!g2) { g2 = { id: uid('G'), jour: g1.jour, salleId: m2.salleId, a0: g1.a0, a1: g1.a1, parts: [], places: [], restants: [], surv: [], manque: 1, nonPlaces: 0 }; R0.groupes.push(g2); }
  } else { g1 = GG[+d0[0]]; g2 = GG[k2]; P = g1 && g1.places[+d0[1]]; }
  if (!P || !g2) return;
  if (g1 === g2 && P.s === seat) { garderScroll(); return; }
  const dm = demiG(g1);
  if (g2.jour !== g1.jour || demiG(g2) !== dm) { msg('Impossible : la salle cible doit être sur la même demi-journée.', false); garderScroll(); return; }
  const R = R0, kA = cleE(P, P);
  // la place vaut pour toute la semaine : le déplacement est reporté sur chaque jour de la même demi-journée
  let Bq = null, jours = 0;
  [...new Set(GG.filter(g => demiG(g) === dm && g.places.some(p => cleE(p, p) === kA)).map(g => g.jour))].forEach(dj => {
    const gA = dj === g1.jour ? g1 : GG.find(g => g.jour === dj && demiG(g) === dm && g.places.some(p => cleE(p, p) === kA));
    let gB = dj === g1.jour ? g2 : GG.find(g => g.jour === dj && demiG(g) === dm && g.salleId === g2.salleId);
    if (!gB) { gB = { id: uid('G'), jour: dj, salleId: g2.salleId, a0: gA.a0, a1: gA.a1, parts: [], places: [], restants: [], surv: [], manque: 1, nonPlaces: 0 }; R.groupes.push(gB); }
    const b = bougerEtu(gA, gB, kA, seat); if (dj === g1.jour) Bq = b; if (b) jours++;
  });
  const vides = R.groupes.filter(g => !g.parts.length); vides.forEach(g => R.groupes.splice(R.groupes.indexOf(g), 1));
  R.groupes.sort((a, b) => a.jour - b.jour || a.a0 - b.a0 || salle(a.salleId).num.localeCompare(salle(b.salleId).num, 'fr', { numeric: true }));
  R.apres.salles = R.groupes.length;
  msg((Bq && Bq.nom ? `Échange : ${nomCourt(P.nom)} ↔ ${nomCourt(Bq.nom)}` : `${nomCourt(P.nom)} → salle ${salle(g2.salleId).num}, place ${seat + 1}`) + (jours > 1 ? ` — reporté sur les ${jours} ${dm === 'matin' ? 'matins' : 'après-midi'} de la semaine` : '') + (vides.length ? ` · ${vides.length} salle(s) libérée(s)` : ''));
  garderScroll();
  propTouchee();   // optimisation appliquée : enregistrement automatique
}
// ----- Plan type : le plan d'une demi-journée (matin / après-midi) appliqué aux autres jours -----
const demiG = g => g.demi || (g.a0 < MIDI ? 'matin' : 'aprem');
const cleEtu = p => cleE(p, p);
function appliquerModele(j0, demi) {
  const R = S().optim || X.prop; if (!R || !X.ecriture) return;
  const T = R.groupes.filter(g => g.jour === j0 && demiG(g) === demi);
  if (!T.length) return;
  if (!confirm(`Appliquer le plan du ${libJour(j0)} ${demi === 'matin' ? 'matin' : 'après-midi'} à tous les autres ${demi === 'matin' ? 'matins' : 'après-midi'} ?\n\nChaque étudiant qui a un écrit reprend la même salle et la même place ; les autres sont placés au plus près de leur classe. Les surveillants restent ceux du jour (emplois du temps et disponibilités).`)) return;
  const modele = {}, salleClasse = {};
  T.forEach(g => (g.places || []).forEach(p => { modele[cleEtu(p)] = { salleId: g.salleId, s: p.s }; (salleClasse[p.classe] = salleClasse[p.classe] || {})[g.salleId] = ((salleClasse[p.classe] || {})[g.salleId] || 0) + 1; }));
  const sallesT = [...new Set(T.map(g => g.salleId))];
  const bilan = { jours: 0, memes: 0, autres: 0, sans: [] };
  const jours = [...new Set(R.groupes.filter(g => g.jour !== j0 && demiG(g) === demi).map(g => g.jour))];
  jours.forEach(j => {
    const anciens = R.groupes.filter(g => g.jour === j && demiG(g) === demi);
    const partInfo = {}, etus = [];
    anciens.forEach(g => { g.parts.forEach(p => { partInfo[p.epId] = partInfo[p.epId] || p; });
      (g.places || []).concat(g.restants || []).forEach(p => etus.push({ id: p.id, nom: p.nom, classe: p.classe || (g.parts.find(q => q.epId === p.epId) || {}).classe, epId: p.epId, salle0: g.salleId, s0: p.s })); });
    const autres = R.groupes.filter(g => g.jour === j && !anciens.includes(g));
    // salle libre ? (épreuves figées / oraux / autres groupes du jour)
    const libreSalle = (id, a0, a1) => !S().epreuves.some(e => !R.epIds.includes(e.id) && e.jour === j && e.salles.some(sa => sa.id === id) && ov(h2m(e.debut), h2m(e.fin), a0, a1))
      && !autres.some(g => g.salleId === id && ov(g.a0, g.a1, a0, a1));
    const occ = {};   // salleId|place → [{a0,a1,epId,classe}]
    // une place appartient à un seul étudiant pour toute la demi-journée ; un étudiant garde sa place pour tous ses écrits
    const pris = (id, st, P, k) => (occ[id + '|' + st] || []).some(o => o.k !== k);
    const voisinOk = (id, st, P, classe) => { const d = bureaux(id).desks.find(x => x.includes(st)); if (!d) return true; const i = d.indexOf(st);
      return [d[i - 1], d[i + 1]].filter(x => x != null).every(x => (occ[id + '|' + x] || []).every(o => o.classe !== classe && niveau(o.classe) !== niveau(classe))); };
    const deja = {};
    const poser = (e, id, st) => { (occ[id + '|' + st] = occ[id + '|' + st] || []).push({ k: cleEtu(e), epId: e.epId, classe: e.classe }); e.salleId = id; e.s = st; deja[cleEtu(e)] = { salleId: id, s: st }; };
    const reste = [];
    etus.forEach(e => { const P = partInfo[e.epId], m = deja[cleEtu(e)] || modele[cleEtu(e)];
      if (m && m.s < capSalle(m.salleId) && libreSalle(m.salleId, P.a0, P.a1) && !pris(m.salleId, m.s, P, cleEtu(e))) { poser(e, m.salleId, m.s); bilan.memes++; } else reste.push(e); });
    // les autres : salle du plan type où se trouve leur classe, puis autres salles du plan type, puis leur salle d'origine
    reste.forEach(e => { const P = partInfo[e.epId], dj = deja[cleEtu(e)];
      if (dj && libreSalle(dj.salleId, P.a0, P.a1)) { poser(e, dj.salleId, dj.s); bilan.autres++; return; }
      const pref = Object.entries(salleClasse[e.classe] || {}).sort((a, b) => b[1] - a[1]).map(x => x[0]);
      const cands = [...new Set(pref.concat(sallesT, [e.salle0]))].filter(id => libreSalle(id, P.a0, P.a1));
      for (const strict of [true, false]) for (const id of cands) { if (e.salleId) break;
        for (let st = 0; st < capSalle(id); st++) if (!pris(id, st, P, cleEtu(e)) && (!strict || voisinOk(id, st, P, e.classe))) { poser(e, id, st); bilan.autres++; break; } }
      if (!e.salleId && !bilan.sans.includes(`${libJour(j)} : ${nomCourt(e.nom)} (${e.classe})`)) bilan.sans.push(`${libJour(j)} : ${nomCourt(e.nom)} (${e.classe})`); });
    // nouveaux groupes : par salle, épreuves qui se chevauchent
    const nv = [], parSalle = {};
    etus.filter(e => e.salleId).forEach(e => (parSalle[e.salleId] = parSalle[e.salleId] || []).push(e));
    Object.keys(parSalle).forEach(id => {
      const eps = {}; parSalle[id].forEach(e => (eps[e.epId] = eps[e.epId] || []).push(e));
      const parts = Object.keys(eps).map(ep => { const P = partInfo[ep], L = eps[ep], D = bureaux(id).desks;
        const c = L.map(e => { const d = D.find(x => x.includes(e.s)); return d ? d.indexOf(e.s) % 2 : 0; }), un = c.filter(x => x === 1).length;
        return Object.assign({ epId: ep, classe: P.classe, matiere: P.matiere, a0: P.a0, a1: P.a1, n: L.length }, R.params && R.params.binome ? { cote: un * 2 > c.length ? 1 : 0 } : {}); }).sort((a, b) => a.a0 - b.a0);
      const gc = { id: uid('G'), jour: j, salleId: id, a0: Math.min(...parts.map(p => p.a0)), a1: Math.max(...parts.map(p => p.a1)), parts, surv: [], restants: [], nonPlaces: 0,
        places: parSalle[id].map(e => ({ s: e.s, id: e.id, nom: e.nom, classe: e.classe, epId: e.epId })) };
      gc.pic = nbEtus(gc); nv.push(gc);
    });
    // surveillants : ceux du jour (emplois du temps), en priorité celui qui avait déjà la salle, selon les disponibilités
    const pool = [...new Set([].concat(...anciens.map(g => g.surv)))], occS = [];
    autres.forEach(g => g.surv.forEach(x => occS.push({ x, a0: g.a0, a1: g.a1 })));
    nv.sort((a, b) => b.pic - a.pic).forEach(g => {
      const pref = [].concat(...anciens.filter(h => h.salleId === g.salleId).map(h => h.surv), ...anciens.filter(h => h.parts.some(p => g.parts.some(q => q.epId === p.epId))).map(h => h.surv), pool);
      const sid = pref.find(x => { const v = surv(x); return v && dispoOk(v, j, g.a0, g.a1) && !occS.some(o => o.x === x && ov(o.a0, o.a1, g.a0, g.a1)); });
      if (sid) { g.surv = [sid]; occS.push({ x: sid, a0: g.a0, a1: g.a1 }); } g.manque = sid ? 0 : 1; });
    anciens.forEach(g => R.groupes.splice(R.groupes.indexOf(g), 1));
    nv.forEach(g => R.groupes.push(g)); bilan.jours++;
  });
  R.groupes.sort((a, b) => a.jour - b.jour || a.a0 - b.a0 || salle(a.salleId).num.localeCompare(salle(b.salleId).num, 'fr', { numeric: true }));
  R.apres.salles = R.groupes.length; R.apres.hSalle = R.groupes.reduce((t, g) => t + g.a1 - g.a0, 0); R.apres.hSurv = R.groupes.reduce((t, g) => t + (g.a1 - g.a0) * g.surv.length, 0);
  const gardes = new Set([].concat(...R.groupes.map(g => g.surv))), init = new Set([].concat(...S().epreuves.filter(e => R.epIds.includes(e.id)).map(e => [].concat(...e.salles.map(sa => sa.surv)))));
  R.liberes = [...init].filter(x => !gardes.has(x));
  msg(`Plan type appliqué à ${bilan.jours} ${demi === 'matin' ? 'matin(s)' : 'après-midi'} : ${bilan.memes} étudiant(s) à la même place, ${bilan.autres} placé(s) au plus près${bilan.sans.length ? `, ${bilan.sans.length} sans place` : ''}.`, !bilan.sans.length);
  if (bilan.sans.length) R.sansPlace = (R.sansPlace || []).concat(bilan.sans.map(x => 'Plan type — sans place : ' + x));
  propTouchee();
  garderScroll();
}
const vueEDT = () => X.onglet === 'plans';
// Optimisation & plans : places fixes toute la semaine → un seul plan par salle et par demi-journée (sans jours)
function fusion(R) {
  const M = {};
  (R && R.groupes || []).forEach((g, k) => { const d = demiG(g), key = d + '|' + g.salleId; let m = M[key];
    if (!m) m = M[key] = { id: 'M|' + key, merged: true, demi: d, jour: g.jour, salleId: g.salleId, a0: g.a0, a1: g.a1, parts: [], places: [], restants: [], surv: [], src: [] };
    m.src.push(k); m.a0 = Math.min(m.a0, g.a0); m.a1 = Math.max(m.a1, g.a1);
    g.parts.forEach(p => { if (!m.parts.some(q => q.epId === p.epId)) m.parts.push(p); });
    const vu = new Set(m.places.concat(m.restants).map(p => cleE(p, p)));
    (g.places || []).forEach(p => { const c = cleE(p, p); if (!vu.has(c)) { vu.add(c); m.places.push(p); } });
    (g.restants || []).forEach(p => { const c = cleE(p, p); if (!vu.has(c)) { vu.add(c); m.restants.push(p); } });
    (g.surv || []).forEach(x => { if (!m.surv.includes(x)) m.surv.push(x); }); });
  return Object.values(M).map(m => Object.assign(m, { pic: nbEtus(m), nonPlaces: new Set(m.restants.map(p => cleE(p, p))).size }))
    .sort((a, b) => (a.demi === 'matin' ? 0 : 1) - (b.demi === 'matin' ? 0 : 1) || salle(a.salleId).num.localeCompare(salle(b.salleId).num, 'fr', { numeric: true }));
}
const fusionVue = () => !vueEDT() && !X.vueEmarg;
const grpVue = () => fusionVue() ? (X.mergeG = fusion(S().optim || X.prop)) : grpSrc();
const kDe = g => g.merged ? "'m" + X.mergeG.indexOf(g) + "'" : grpSrc().indexOf(g);
const kId = g => g.merged ? 'm' + X.mergeG.indexOf(g) : grpSrc().indexOf(g);
const libDemi = d => d === 'matin' ? 'Matin' : 'Après-midi';
// re-place une salle sur une demi-journée pour TOUTE la semaine (mêmes places chaque jour)
function replacerSemaine(R, salleId, demi) {
  const G = R.groupes.filter(g => g.salleId === salleId && (!demi || demiG(g) === demi));
  [...new Set(G.map(demiG))].forEach(d => {
    const H = G.filter(g => demiG(g) === d), parC = {};
    H.forEach(g => (g.places || []).concat(g.restants || []).forEach(p => { const c = p.classe || (g.parts.find(q => q.epId === p.epId) || {}).classe, x = (parC[c] = parC[c] || { etus: [], vu: new Set(), cote: (g.parts.find(q => q.classe === c) || {}).cote }); const k = cleE(p, p); if (!x.vu.has(k)) { x.vu.add(k); x.etus.push({ id: p.id, nom: p.nom }); } }));
    const V = { salleId, a0: 0, a1: 1, parts: Object.keys(parC).map(c => ({ epId: 'V' + c, classe: c, a0: 0, a1: 1, n: parC[c].etus.length, etus: parC[c].etus, cote: parC[c].cote })) };
    placer(V, R.params || {}); const siege = {}; V.places.forEach(p => { siege[cleE(p, p)] = p.s; });
    H.forEach(g => { const T = (g.places || []).concat(g.restants || []).map(p => Object.assign({}, p, { classe: p.classe || (g.parts.find(q => q.epId === p.epId) || {}).classe }));
      g.places = []; g.restants = [];
      T.forEach(p => { const st = siege[cleE(p, p)]; if (st == null) { delete p.s; g.restants.push(p); } else g.places.push(Object.assign(p, { s: st })); });
      g.nonPlaces = new Set(g.restants.map(p => cleE(p, p))).size; g.pic = nbEtus(g); });
  });
}
const grpSrc = () => vueEDT() ? (X.edtG || (X.edtG = groupesEDT())) : (S().optim || X.prop || { groupes: [] }).groupes;
// Plans fidèles à l'emploi du temps : chaque écrit dans ses salles, effectifs répartis comme dans l'EDT, surveillants de l'EDT
function groupesEDT() {
  const s = S(), parts = {};
  s.epreuves.filter(e => !estOral(e) && e.salles.length).forEach(e => {
    const a0 = h2m(e.debut), a1 = h2m(e.fin), pt = partage(e);
    let E = presents(e.classe).map(x => ({ id: x.id, nom: x.nom })).sort((a, b) => nomTri(a.nom).localeCompare(nomTri(b.nom), 'fr'));
    const n = effPresent(e.classe); while (E.length < n) E.push({ id: '', nom: 'Étudiant ' + (E.length + 1) });
    let off = 0; const dm = a0 < 12 * 60 ? 'matin' : 'aprem', parSalle = {}, EP = edtPl();
    E = E.filter(x => !EP.abs[e.jour + '|' + dm + '|' + cleE(x, { classe: e.classe })]);   // absents sur cette demi-journée seulement
    e.salles.forEach((sa, i) => { const k = i === e.salles.length - 1 ? Math.max(0, E.length - off) : (pt[sa.id] || 0);
      E.slice(off, off + k).forEach(x => { const o = EP.salle[e.jour + '|' + dm + '|' + cleE(x, { classe: e.classe })], sid = o && salle(o) && salle(o).num ? o : sa.id; (parSalle[sid] = parSalle[sid] || []).push(x); }); off += k; });
    e.salles.forEach(sa => { parSalle[sa.id] = parSalle[sa.id] || []; });
    Object.keys(parSalle).forEach(sid => { const sa = e.salles.find(x => x.id === sid) || {}, L = parSalle[sid]; if (!L.length && !e.salles.some(x => x.id === sid)) return;
      (parts[e.jour + '|' + (a0 < 12 * 60 ? 0 : 1) + '|' + sid] = parts[e.jour + '|' + (a0 < 12 * 60 ? 0 : 1) + '|' + sid] || []).push({ epId: e.id, classe: e.classe, matiere: e.matiere, a0, a1, n: L.length, etus: L, surv: sa.surv || [], cren: sa.cren || {} }); });
  });
  const G = [];
  Object.keys(parts).forEach(key => { const z = key.split('|'), j = +z[0], salleId = z.slice(2).join('|'), P = parts[key].sort((a, b) => a.a0 - b.a0);
    G.push({ id: 'T' + key, jour: j, salleId, a0: Math.min(...P.map(p => p.a0)), a1: Math.max(...P.map(p => p.a1)), parts: P, surv: [], cren: {} }); });
  G.forEach(g => {
    const fen = {}; g.parts.forEach(p => p.surv.forEach(x => { if (!g.surv.includes(x)) g.surv.push(x); const w = p.cren[x] ? [h2m(p.cren[x][0]), h2m(p.cren[x][1])] : [p.a0, p.a1]; fen[x] = fen[x] ? [Math.min(fen[x][0], w[0]), Math.max(fen[x][1], w[1])] : w; }));
    g.surv.forEach(x => { if (fen[x][0] > g.a0 || fen[x][1] < g.a1) g.cren[x] = [m2h(fen[x][0]), m2h(fen[x][1])]; });
    const cls = [...new Set(g.parts.map(p => p.classe))];
    if (cls.length === 2) g.parts.forEach(p => { p.cote = cls.indexOf(p.classe); });
    if (cls.length <= 2) placerB(g);
    if (cls.length > 2 || g.nonPlaces > 0) { g.parts.forEach(p => { delete p.cote; }); placer(g, { unSurDeux: true }); }
    siegesEDT(g);
    g.pic = nbEtus(g); g.manque = g.surv.length ? 0 : 1;
    g.parts.forEach(p => { delete p.etus; delete p.surv; delete p.cren; });
  });
  return G.sort((a, b) => a.jour - b.jour || a.a0 - b.a0 || salle(a.salleId).num.localeCompare(salle(b.salleId).num, 'fr', { numeric: true }));
}
// retouches de l'onglet Plans de classe (enregistrées avec la simulation) : salle et place choisies à la main, par étudiant et demi-journée
const edtPl = () => { const s = S(); s.edtPl = s.edtPl || {}; s.edtPl.salle = s.edtPl.salle || {}; s.edtPl.siege = s.edtPl.siege || {}; s.edtPl.abs = s.edtPl.abs || {}; return s.edtPl; };
function siegesEDT(g) {
  const EP = edtPl(), pre = g.jour + '|' + demiG(g) + '|' + g.salleId + '|', nS = sieges(g.salleId).L.length;
  g.restants = g.restants || [];
  Object.keys(EP.siege).filter(x => x.startsWith(pre)).forEach(x => { const kA = x.slice(pre.length), st = EP.siege[x], A = (g.places || []).filter(p => cleE(p, p) === kA);
    if (st == null || st >= nS) return;
    if (!A.length) {   // sans place (salle pleine) : il prend la place choisie, l'occupant éventuel passe sans place
      const Rr = g.restants.filter(p => cleE(p, p) === kA); if (!Rr.length) return;
      const O = (g.places || []).filter(p => p.s === st && cleE(p, p) !== kA);
      O.forEach(p => { g.places.splice(g.places.indexOf(p), 1); delete p.s; g.restants.push(p); });
      Rr.forEach(p => { g.restants.splice(g.restants.indexOf(p), 1); p.s = st; g.places.push(p); }); return; }
    if (A[0].s === st) return; const old = A[0].s;
    (g.places || []).filter(p => p.s === st && cleE(p, p) !== kA).forEach(p => { p.s = old; }); A.forEach(p => { p.s = st; }); });
  g.nonPlaces = new Set(g.restants.map(p => cleE(p, p))).size;
}
function edtReinit() { if (!confirm('Revenir à la répartition et aux places calculées depuis l’emploi du temps ? Les déplacements faits à la main dans cet onglet seront effacés (les surveillants et les absents sont conservés).')) return;
  S().edtPl = { salle: {}, siege: {}, abs: edtPl().abs }; X.edtG = null; srcPlan('edt'); modifie(); msg('Places recalculées depuis l’emploi du temps.'); garderScroll(); }
// fige salle + place de chaque étudiant des salles touchées : une retouche ne fait bouger personne d'autre
function edtFiger(...L) { const EP = edtPl();
  L.forEach(g => { if (!g) return; const pj = pjDe(g); uniqEtus(g.places || []).forEach(p => { const c = cleE(p, p);
    if (!Object.keys(EP.siege).some(x => x.startsWith(pj) && x.endsWith('|' + c))) EP.siege[pj + g.salleId + '|' + c] = p.s;
    if (!EP.salle[pj + c]) EP.salle[pj + c] = g.salleId; }); }); }
// déplace P1 (placé dans a, ou sans place dans a.restants) vers la place « seat » de b (même demi-journée) ; occupant = échange
function edtDeplacer(a, P1, b, seat) {
  if (a === b && P1.s === seat) { garderScroll(); return; }
  if (b.jour !== a.jour || demiG(b) !== demiG(a)) { msg('Impossible : la salle cible doit être sur la même demi-journée.', false); garderScroll(); return; }
  edtFiger(a, b);
  const EP = edtPl(), pj = a.jour + '|' + demiG(a) + '|', kA = cleE(P1, P1), Bq = (b.places || []).find(q => q.s === seat && cleE(q, q) !== kA), kB = Bq && cleE(Bq, Bq);
  const oter = k => Object.keys(EP.siege).filter(x => x.startsWith(pj) && x.endsWith('|' + k)).forEach(x => delete EP.siege[x]);
  oter(kA); if (kB) oter(kB);
  if (a !== b) { EP.salle[pj + kA] = b.salleId; if (kB) EP.salle[pj + kB] = a.salleId; }
  EP.siege[pj + b.salleId + '|' + kA] = seat; if (kB && P1.s != null) EP.siege[pj + a.salleId + '|' + kB] = P1.s;
  X.edtG = null; srcPlan('edt'); modifie();
  msg(Bq ? `Échange : ${nomCourt(P1.nom)} ↔ ${nomCourt(Bq.nom)}` : `${nomCourt(P1.nom)} → salle ${salle(b.salleId).num}, place ${seat + 1}`); garderScroll();
}
// ----- Menu d'une place (onglet Plans de classe) : ajouter, échanger, déplacer, absent -----
const pjDe = g => g.jour + '|' + demiG(g) + '|';
function siegeMenu(ev, k, seat) {
  ev.stopPropagation(); ev.preventDefault(); if (!X.ecriture || !vueEDT()) return;
  const old = $('exEtuMenu'); if (old) old.remove();
  const GG = grpSrc(), g = GG[k]; if (!g) return;
  const P = uniqEtus((g.places || []).filter(p => p.s === seat))[0], d = demiG(g), N = sieges(g.salleId).L.length;
  const lib = p => `${nomTri(p.nom)} (${p.classe})`, opt = (v, t) => `<option value="${v}">${esc(t)}</option>`;
  X._sm = [];   // choix du menu (référencés par indice : pas d'échappement d'identifiants)
  const ref = o => X._sm.push(o) - 1;
  let corps = '';
  if (P) {
    const autres = uniqEtus(g.places || []).filter(q => cleE(q, q) !== cleE(P, P)).sort((x, y) => x.s - y.s);
    const occS = new Set((g.places || []).map(q => q.s)), libres = Array.from({ length: N }, (_, i) => i).filter(i => !occS.has(i));
    const a = `'${esc(P.id || '')}','${esc(P.classe)}','${esc(P.nom).replace(/&#39;/g, '')}'`;
    corps = `<div style="font-weight:900;color:#1A4E8A">${esc(nomTri(P.nom))}</div><div style="color:#64748b;font-size:11.5px;margin-bottom:8px">${esc(P.classe)} · salle ${esc(salle(g.salleId).num)} · place ${seat + 1}${estTT(P) ? ' · TT' : ''}</div>
      ${autres.length ? `<label class="text-xs font-bold" style="color:#1A4E8A">🔁 Échanger avec un étudiant de la salle</label><select style="width:100%;height:30px;font-size:12px;margin:2px 0 7px" onchange="if(this.value!=='')EXSIM.edtChoix(${k},${seat},+this.value)"><option value="">Choisir…</option>${autres.map(q => opt(ref({ t: 'swap', g: k, s: q.s }), `Place ${q.s + 1} — ${lib(q)}`)).join('')}</select>` : ''}
      ${libres.length ? `<label class="text-xs font-bold" style="color:#1A4E8A">➡ Déplacer vers une place libre</label><select style="width:100%;height:30px;font-size:12px;margin:2px 0 7px" onchange="if(this.value!=='')EXSIM.edtChoix(${k},${seat},+this.value)"><option value="">Choisir…</option>${libres.map(i => opt(ref({ t: 'vers', g: k, s: i }), 'Place ' + (i + 1))).join('')}</select>` : ''}
      <button class="ex-b sm" style="width:100%;margin-bottom:5px;background:#fee2e2;border-color:#dc2626;color:#7f1d1d" onclick="document.getElementById('exEtuMenu').remove();EXSIM.edtAbsJour(${k},${seat})">🚫 Absent ${esc(libJour(g.jour))} ${d === 'matin' ? 'matin' : 'après-midi'} — libérer la place</button>
      <button class="ex-b sm" style="width:100%;margin-bottom:5px" onclick="document.getElementById('exEtuMenu').remove();EXSIM.absBascule(${a})">🚫 Absent toute la semaine</button>
      <button class="ex-b sm" style="width:100%;margin-bottom:5px;background:#fef9c3;border-color:#eab308;color:#713f12" onclick="document.getElementById('exEtuMenu').remove();EXSIM.ttBascule(${a})">${estTT(P) ? '⏱ Retirer le tiers temps' : '⏱ Donner un tiers temps'}</button>`;
  } else {
    // candidats : d'abord ceux qui n'ont pas de place sur cette demi-journée, puis ceux déjà placés (déplacés ici)
    const memes = GG.filter(h => h.jour === g.jour && demiG(h) === d), EP = edtPl(), pj = pjDe(g), vu = new Set();
    const sansPlace = [], absJ = [], absS = [], places = [];
    memes.forEach(h => uniqEtus(h.restants || []).forEach(p => { const c = cleE(p, p); if (!vu.has(c)) { vu.add(c); sansPlace.push({ p, o: { t: 'rest', g: GG.indexOf(h), c } }); } }));
    const clsDemi = [...new Set(S().epreuves.filter(e => !estOral(e) && e.salles.length && e.jour === g.jour && (h2m(e.debut) < MIDI ? 'matin' : 'aprem') === d).map(e => e.classe))];
    Object.keys(EP.abs || {}).filter(x => x.startsWith(pj)).forEach(x => { const c = x.slice(pj.length), cl = c.split('|')[0], e = etudiants(cl).find(y => cleE(y, { classe: cl }) === c) || {};
      const id = c.includes('|') ? '' : c, p = { id, classe: e.classe || cl, nom: e.nom || c.split('|').slice(1).join('|') };
      if (!id) { /* clé « classe|nom » */ } else { clsDemi.forEach(cc => { const y = etudiants(cc).find(z => z.id === id); if (y) { p.classe = cc; p.nom = y.nom; } }); }
      if (!vu.has(c)) { vu.add(c); absJ.push({ p, o: { t: 'absj', g: k, c } }); } });
    clsDemi.forEach(cl => etudiants(cl).forEach(e => { const p = Object.assign({ classe: cl }, e), c = cleE(p, p); if (estAbsent(p) && !vu.has(c)) { vu.add(c); absS.push({ p, o: { t: 'abss', g: k, c, id: e.id || '', cl, nom: e.nom } }); } }));
    memes.forEach(h => uniqEtus(h.places || []).forEach(p => { const c = cleE(p, p); if (!vu.has(c)) { vu.add(c); places.push({ p, h, o: { t: 'place', g: GG.indexOf(h), c } }); } }));
    const tri = L => L.sort((x, y) => nomTri(x.p.nom).localeCompare(nomTri(y.p.nom), 'fr'));
    const og = (t, L, f) => L.length ? `<optgroup label="${esc(t)} (${L.length})">${tri(L).map(x => opt(ref(x.o), f(x))).join('')}</optgroup>` : '';
    const nPrio = sansPlace.length + absJ.length + absS.length;
    corps = `<div style="font-weight:900;color:#1A4E8A">Salle ${esc(salle(g.salleId).num)} · place ${seat + 1} <span style="color:#94a3b8;font-weight:600">(libre)</span></div><div style="color:#64748b;font-size:11.5px;margin-bottom:8px">${esc(libJour(g.jour))} ${d === 'matin' ? 'matin' : 'après-midi'}</div>
      <label class="text-xs font-bold" style="color:#1A4E8A">➕ Ajouter un étudiant à cette place</label>
      <select style="width:100%;height:30px;font-size:12px;margin:2px 0 4px" onchange="if(this.value!=='')EXSIM.edtChoix(${k},${seat},+this.value)"><option value="">${nPrio ? nPrio + ' étudiant(s) sans place à placer en priorité…' : 'Choisir un étudiant…'}</option>
        ${og('⭐ Sans place (salle pleine)', sansPlace, x => lib(x.p))}${og('⭐ Notés absents ce ' + (d === 'matin' ? 'matin' : 'après-midi'), absJ, x => lib(x.p))}${og('⭐ Notés absents toute la semaine', absS, x => lib(x.p))}
        ${og('Déjà placés — déplacer ici', places, x => `${lib(x.p)} · salle ${salle(x.h.salleId).num} place ${x.p.s + 1}`)}</select>
      <p class="text-xs text-gray-400" style="margin:0 0 6px">${nPrio ? '⭐ = pas encore placés : proposés en premier.' : 'Tous les étudiants de cette demi-journée sont placés : choisir un étudiant le déplace ici.'}</p>`;
  }
  const m = document.createElement('div'); m.id = 'exEtuMenu';
  m.style.cssText = `position:fixed;z-index:100000;left:${Math.min(ev.clientX, innerWidth - 340)}px;top:${Math.max(8, Math.min(ev.clientY + 6, innerHeight - 330))}px;width:330px;background:#fff;border:1.5px solid #1A4E8A;border-radius:10px;box-shadow:0 10px 30px rgba(0,0,0,.25);padding:10px;font-size:13px`;
  m.innerHTML = corps + `<button class="ex-b sm" style="width:100%" onclick="document.getElementById('exEtuMenu').remove()">Fermer</button>`;
  document.body.appendChild(m);
  setTimeout(() => document.addEventListener('click', function f(e) { const x = $('exEtuMenu'); if (x && !x.contains(e.target)) x.remove(); document.removeEventListener('click', f); }), 0);
}
function edtChoix(k, seat, i) {
  const o = (X._sm || [])[i], GG = grpSrc(), g = GG[k], mm = $('exEtuMenu'); if (mm) mm.remove();
  if (!o || !g || !X.ecriture) return;
  const P = uniqEtus((g.places || []).filter(p => p.s === seat))[0];
  if (o.t === 'swap' || o.t === 'vers') { if (P) edtDeplacer(g, P, g, o.s); return; }
  if (o.t === 'rest' || o.t === 'place') { const h = GG[o.g], Q = h && ((h.places || []).concat(h.restants || [])).find(p => cleE(p, p) === o.c); if (Q) edtDeplacer(h, Q, g, seat); return; }
  const EP = edtPl(), pj = pjDe(g);
  if (o.t === 'abss') delete S().absents[o.c];   // rétabli pour la semaine (relancer l'optimisation si besoin)
  if (o.t === 'absj' || o.t === 'abss') {
    edtFiger(g);
    delete (EP.abs || {})[pj + o.c];
    Object.keys(EP.siege).filter(x => x.startsWith(pj) && x.endsWith('|' + o.c)).forEach(x => delete EP.siege[x]);
    EP.salle[pj + o.c] = g.salleId; EP.siege[pj + g.salleId + '|' + o.c] = seat;
    X.edtG = null; srcPlan('edt'); modifie(); msg(`Étudiant rétabli et placé : salle ${salle(g.salleId).num}, place ${seat + 1}`); garderScroll();
  }
}
// absent sur une seule demi-journée (onglet Plans de classe) : sa place est libérée ce jour-là uniquement
function edtAbsJour(k, seat) {
  const g = grpSrc()[k]; if (!g || !X.ecriture) return;
  const P = uniqEtus((g.places || []).filter(p => p.s === seat))[0]; if (!P) return;
  edtFiger(...grpSrc().filter(h => pjDe(h) === pjDe(g)));
  const EP = edtPl(), pj = pjDe(g), c = cleE(P, P);
  EP.abs[pj + c] = true; delete EP.salle[pj + c];
  Object.keys(EP.siege).filter(x => x.startsWith(pj) && x.endsWith('|' + c)).forEach(x => delete EP.siege[x]);
  X.edtG = null; srcPlan('edt'); modifie(); msg(`${nomCourt(P.nom)} noté absent ${libJour(g.jour)} ${demiG(g) === 'matin' ? 'matin' : 'après-midi'} : place ${seat + 1} libérée.`); garderScroll();
}
function edtAbsRet(key) { const EP = edtPl(); delete EP.abs[key]; X.edtG = null; srcPlan('edt'); modifie(); msg('Étudiant rétabli sur la demi-journée.'); garderScroll(); }
// remet une salle (jour + demi-journée) dans l'état calculé depuis l'emploi du temps : ses déplacements manuels sont annulés
function edtReinitSalle(k) {
  const g = grpSrc()[k]; if (!g || !X.ecriture) return;
  const lab = `la salle ${salle(g.salleId).num} (${libJour(g.jour)} ${demiG(g) === 'matin' ? 'matin' : 'après-midi'})`;
  if (!confirm(`Remettre à zéro ${lab} ?\n\nLes étudiants déplacés à la main retrouvent leur salle et leur place d'origine. Les absents, tiers temps et surveillants sont conservés.`)) return;
  const s = S(), EP = edtPl(), pj = pjDe(g), sauve = s.edtPl;
  s.edtPl = { salle: {}, siege: {}, abs: EP.abs }; const G0 = groupesEDT(); s.edtPl = sauve;
  const o = G0.find(h => h.jour === g.jour && demiG(h) === demiG(g) && h.salleId === g.salleId);
  const cles = new Set([].concat(g.places || [], g.restants || [], o ? (o.places || []).concat(o.restants || []) : []).map(p => cleE(p, p)));
  Object.keys(EP.siege).filter(x => x.startsWith(pj + g.salleId + '|') || (x.startsWith(pj) && cles.has(x.slice(x.indexOf('|', pj.length) + 1)))).forEach(x => delete EP.siege[x]);
  Object.keys(EP.salle).filter(x => x.startsWith(pj) && (cles.has(x.slice(pj.length)) || EP.salle[x] === g.salleId)).forEach(x => delete EP.salle[x]);
  X.edtG = null; srcPlan('edt'); modifie(); msg(`${lab.charAt(0).toUpperCase() + lab.slice(1)} remise à zéro.`); garderScroll();
}
// surveillants de l'onglet Plans de classe = ceux de l'emploi du temps : on modifie directement les salles des épreuves concernées
const edtSas = g => g.parts.map(p => { const e = S().epreuves.find(x => x.id === p.epId), sa = e && e.salles.find(x => x.id === g.salleId); return sa && { e, sa }; }).filter(Boolean);
function edtSurvMaj(g, f, txt) {
  const L = edtSas(g); if (!L.length) { msg('Cette salle n’est pas prévue dans l’emploi du temps de ces épreuves : ajoutez-la d’abord dans l’emploi du temps.', false); garderScroll(); return; }
  L.forEach(({ sa }) => { sa.surv = sa.surv || []; sa.cren = sa.cren || {}; f(sa); });
  X.edtG = null; modifie(); if (txt) msg(txt + ' — emploi du temps mis à jour'); garderScroll();
}
function vPlansEDT() {
  X.edtG = groupesEDT(); X.focClasse = null;
  const modes = `<div class="flex gap-2 items-center flex-wrap mb-3"><span class="text-xs font-black uppercase text-gray-400">Afficher</span><button class="ex-b ${X.planMode === 'classe' ? '' : 'pri'}" onclick="EXSIM.planMode('salle')">🏫 Par salle</button><button class="ex-b ${X.planMode === 'classe' ? 'pri' : ''}" onclick="EXSIM.planMode('classe')">🎓 Par classe, sur la semaine</button></div>`;
  if (X.planMode === 'classe') return modes + vPlansClasse();
  const nO = S().epreuves.filter(estOral).length, sans = S().epreuves.filter(e => !estOral(e) && !e.salles.length).length;
  return modes + `<div class="ex-card"><h3>🪑 Plans de classe — fidèles à l'emploi du temps</h3>
    <p class="text-sm" style="line-height:1.6">Chaque écrit est placé <b>dans les salles choisies dans l'emploi du temps</b>, avec la répartition des effectifs (demi-groupes compris) et les surveillants affectés. Deux épreuves dans la même salle : une à gauche, l'autre à droite de chaque bureau quand c'est possible. Aucune optimisation ici : pour regrouper et libérer des salles, voir l'onglet Optimisation.</p>
    ${X.ecriture ? `<p class="text-xs" style="color:#1A4E8A">✋ Glissez un étudiant vers une autre place ou une autre salle de la même demi-journée (place occupée = échange) · cliquez sur un nom pour le noter absent · 👁 les surveillants choisis ici sont reportés dans l’emploi du temps.${Object.keys(edtPl().salle).length + Object.keys(edtPl().siege).length ? ` <button class="ex-b sm" onclick="EXSIM.edtReinit()">↺ Annuler les déplacements manuels</button>` : ''}</p>` : ''}
    ${nO ? `<p class="text-xs text-gray-500">🗣 ${nO} oral(aux) non représenté(s).</p>` : ''}${sans ? `<p class="text-xs" style="color:#b45309">⚠ ${sans} écrit(s) sans salle dans l'emploi du temps.</p>` : ''}</div>`
    + plansTous({ groupes: X.edtG, params: {} });
}

/* ----- Plans par classe sur la semaine + étiquettes de table -----
   Source : plans de l'emploi du temps (modifiables) ou, si elle est appliquée, l'optimisation (lecture : on déplace dans son onglet). */
// S().planSrc : jeu de plans retenu pour les places par classe et les étiquettes = le dernier modifié (ou choisi)
function srcPlan(v) { S().planSrc = v; }
const planSrc = () => { if (!S().optim) return 'edt'; const E = S().edtPl || {}; return S().planSrc || (Object.keys(E.salle || {}).length || Object.keys(E.siege || {}).length || Object.keys(E.abs || {}).length ? 'edt' : 'optim'); };
const pcOptim = () => planSrc() === 'optim';
const pcGroupes = () => pcOptim() ? S().optim.groupes : vueEDT() ? grpSrc() : groupesEDT();
const pcA = (g, c) => (g.places || []).concat(g.restants || []).some(p => p.classe === c);
const pcClasses = () => S().classes.map(c => c.classe).filter(c => S().epreuves.some(e => e.classe === c && !estOral(e) && e.salles.length));
const pcCle = (j, d) => j + '|' + d + '|';
const demiCourt = d => (d === 'matin' ? 'matin' : 'après-midi');
// Demi-journées d'écrit de la classe : { cle, jour, demi, G:[{g,k}], eps }
function pcCreneaux(c) {
  const M = {}, add = (j, d) => M[pcCle(j, d)] = M[pcCle(j, d)] || { cle: pcCle(j, d), jour: j, demi: d, G: [], eps: [] };
  S().epreuves.filter(e => e.classe === c && !estOral(e) && e.salles.length).forEach(e => add(e.jour, h2m(e.debut) < MIDI ? 'matin' : 'aprem').eps.push(e));
  pcGroupes().forEach((g, k) => { if (pcA(g, c)) add(g.jour, demiG(g)).G.push({ g, k }); });
  return Object.values(M).map(x => { x.eps.sort((a, b) => h2m(a.debut) - h2m(b.debut)); return x; }).sort((a, b) => a.jour - b.jour || (a.demi === 'matin' ? 0 : 1) - (b.demi === 'matin' ? 0 : 1));
}
// Position d'un étudiant sur une demi-journée : { t:'place', g, k, s } | { t:'sans' } | { t:'abs' } | null
function pcPos(cr, key) {
  for (const { g, k } of cr.G) { const p = (g.places || []).find(q => cleE(q, q) === key); if (p) return { t: 'place', g, k, s: p.s, p }; }
  if (!pcOptim() && edtPl().abs[cr.cle + key]) return { t: 'abs' };
  return cr.G.some(({ g }) => (g.restants || []).some(q => cleE(q, q) === key)) ? { t: 'sans' } : null;
}
function pcEtudiants(c, CR) { // présents, dans l'ordre alphabétique (fiches réelles, ou étudiants fictifs si la classe est saisie en effectif)
  const vu = {}, add = p => { const k = cleE(p, p); if (!vu[k]) vu[k] = Object.assign({ cle: k }, p, { classe: c }); };
  presents(c).forEach(e => add({ id: e.id, nom: e.nom, classe: c }));
  CR.forEach(x => x.G.forEach(({ g }) => (g.places || []).concat(g.restants || []).filter(p => p.classe === c).forEach(add)));
  return Object.values(vu).sort((a, b) => nomTri(a.nom).localeCompare(nomTri(b.nom), 'fr', { numeric: true }));
}
const pcRef = CR => CR.find(x => x.cle === X.pcRefK) || CR[0];
const pcArg = e => `'${esc(e.id || '')}','${esc(e.classe)}','${esc(e.nom).replace(/&#39;/g, '')}'`;
const ETIQ = { 8: ['8 par page · 99 × 68 mm', 2, 4, 99.1, 67.7, 4.65, 13.1, 2.5], 14: ['14 par page · 99 × 38 mm', 2, 7, 99.1, 38.1, 4.65, 15.15, 2.5], 21: ['21 par page · 63 × 38 mm', 3, 7, 63.5, 38.1, 7.25, 15.15, 2.5], 24: ['24 par page · 70 × 37 mm', 3, 8, 70, 37, 0, 0.5, 0] };
function vPlansClasse() {
  const C = pcClasses(), opt = pcOptim(); if (!C.length) return '<div class="ex-card">Aucun écrit avec une salle : complétez d’abord l’emploi du temps.</div>';
  if (!C.includes(X.pcClasse)) X.pcClasse = C.includes(X.classeSel) ? X.classeSel : C[0];
  const c = X.pcClasse, CR = pcCreneaux(c), E = pcEtudiants(c, CR), ec = X.ecriture && !opt, coul = couleur(c), ref = pcRef(CR);
  const absS = etudiants(c).map(e => Object.assign({ classe: c }, e)).filter(estAbsent);
  let stables = 0;
  const lignes = E.map((e, i) => { const P = CR.map(x => pcPos(x, e.cle)), pl = P.filter(p => p && p.t === 'place'), base = pl[0], id = p => p.g.salleId + '|' + p.s;
    if (pl.length && pl.every(p => id(p) === id(base))) stables++;
    return `<tr><td style="color:#94a3b8;font-size:11px">${i + 1}</td><td style="white-space:nowrap"><b>${esc(nomTri(e.nom))}</b>${estTT(e) ? ' <b class="ex-tt">TT</b>' : ''}</td>${P.map((p, n) => { const x = CR[n];
      if (!p) return '<td style="text-align:center;color:#cbd5e1">—</td>';
      if (p.t === 'abs') return `<td style="text-align:center"><button class="ex-pc abs" ${ec ? `onclick="EXSIM.pcRetablir('${esc(x.cle)}',${i})" title="Cliquer pour le noter présent"` : 'disabled'}>🚫 Absent${ec ? ' ↺' : ''}</button></td>`;
      if (p.t === 'sans') return '<td style="text-align:center"><span class="ex-pc sans">⚠ Sans place</span></td>';
      const autre = base && id(p) !== id(base);
      return `<td style="text-align:center"><span class="ex-pcg"><button class="ex-pc ${autre ? 'chg' : ''}" ${ec ? `onclick="EXSIM.siegeMenu(event,${p.k},${p.s})" title="Échanger, déplacer, absent"` : 'disabled'}><span>S. ${esc(salle(p.g.salleId).num)}</span> <b>${p.s + 1}</b></button>${ec ? `<button class="ex-pcx" title="Absent ${esc(libJour(x.jour))} ${demiCourt(x.demi)}" onclick="EXSIM.edtAbsJour(${p.k},${p.s})">🚫</button>` : ''}</span></td>`; }).join('')}
      <td>${X.ecriture ? `<button class="ex-b sm" style="padding:0 8px;color:#b91c1c;white-space:nowrap" title="Ne viendra pas de la semaine : sa place est libérée partout" onclick="EXSIM.absBascule(${pcArg(e)})">🚫 Semaine</button>` : ''}</td></tr>`; }).join('');
  X._pcE = E.map(e => e.cle);
  const jours = [...new Set(CR.map(x => x.jour))]; if (X.pcJour != null && !jours.includes(X.pcJour)) X.pcJour = null;
  X.focClasse = c;
  const plans = CR.filter(x => X.pcJour == null || x.jour === X.pcJour).map(x => `<div class="ex-card" style="padding:16px 18px;margin:0;max-width:100%"><h3 style="margin:0 0 4px;color:#1A4E8A;font-size:14px;text-transform:none;letter-spacing:0">📅 ${esc(libJour(x.jour))} — ${demiCourt(x.demi)}</h3>
      <p class="text-xs text-gray-500" style="margin:0 0 10px">${x.eps.map(e => `<b>${esc(e.matiere || 'Épreuve')}</b> ${esc(e.debut)}–${esc(e.fin)}`).join(' · ')}</p>
      <div style="display:flex;flex-wrap:wrap;gap:18px">${x.G.map(({ g, k }) => { const W = sieges(g.salleId).W, z = X.pcJour == null ? Math.min(0.8, 640 / W) : Math.min(1, 1000 / W), autres = [...new Set(g.parts.map(p => p.classe))].filter(y => y !== c);
        return `<div style="max-width:100%"><div class="text-xs" style="margin-bottom:5px"><b style="font-size:13px">Salle ${esc(salle(g.salleId).num)}</b> · ${uniqEtus((g.places || []).filter(p => p.classe === c)).length} étudiant(s) de la classe${autres.length ? ` · avec ${esc(autres.join(', '))} (en gris)` : ''}</div><div style="overflow:auto">${planHtml(g, z, opt ? null : k)}</div></div>`; }).join('') || '<span class="text-xs text-gray-400">Aucun plan : tous absents ou épreuve non placée.</span>'}</div></div>`).join('');
  X.focClasse = null;
  const f = X.pcFmt || 14, m = X.pcEtMode || 'place';
  return `<div class="ex-card"><h3>🎓 Plan de la classe sur la semaine</h3>
    <div class="flex gap-2 flex-wrap mb-3">${C.map((x, i) => `<button class="ex-b sm" style="${x === c ? `background:${couleur(x)};border-color:${couleur(x)};color:#fff` : ''}" onclick="EXSIM.pcClasse(${i})"><span class="ex-dot" style="background:${x === c ? '#fff' : couleur(x)}"></span> ${esc(x)}</button>`).join('')}</div>
    ${S().optim ? `<div class="ex-warn" style="margin-bottom:12px">Une optimisation est appliquée : elle a ses propres places. Choisissez les plans à afficher et à imprimer :
      <button class="ex-b sm ${opt ? '' : 'pri'}" onclick="EXSIM.pcSrc('edt')">Emploi du temps</button> <button class="ex-b sm ${opt ? 'pri' : ''}" onclick="EXSIM.pcSrc('optim')">Après optimisation</button>${opt ? '<br>Pour déplacer un étudiant dans ces plans, utilisez l’onglet « Optimisation & plans ».' : ''}</div>` : ''}
    <div class="flex gap-2 flex-wrap items-center text-sm" style="margin-bottom:12px"><span class="ex-chip" style="margin:0"><b>${E.length}</b>&nbsp;étudiant(s) attendu(s)</span><span class="ex-chip" style="margin:0"><b>${CR.length}</b>&nbsp;demi-journée(s) d’écrit</span><span class="ex-chip" style="margin:0;${stables === E.length ? 'background:#ecfdf5;color:#047857' : 'background:#fffbeb;color:#b45309'}"><b>${stables}</b>&nbsp;gardent la même place toute la semaine</span>
      ${ec && CR.length > 1 ? `<span style="flex:1"></span><span class="text-xs text-gray-500">Mêmes places que</span><select style="width:auto;height:32px;font-size:12px" onchange="EXSIM.pcRef(this.value)">${CR.map(x => `<option value="${esc(x.cle)}" ${x === ref ? 'selected' : ''}>${esc(libJour(x.jour))} ${demiCourt(x.demi)}</option>`).join('')}</select><button class="ex-b sm vio" title="Reprend ces places sur les autres demi-journées où la même salle est utilisée" onclick="EXSIM.pcMemePlaces()">📌 Appliquer à toute la semaine</button>` : ''}</div>
    <div style="overflow-x:auto"><table class="ex-tbl ex-pct"><thead><tr><th></th><th>Étudiant</th>${CR.map(x => `<th style="text-align:center;min-width:120px" title="${esc(x.eps.map(e => (e.matiere || 'Épreuve') + ' ' + e.debut + '–' + e.fin).join(' · '))}">${esc(libJour(x.jour))}<br><span style="font-weight:600;text-transform:none;letter-spacing:0">${demiCourt(x.demi)}</span></th>`).join('')}<th></th></tr></thead><tbody>${lignes}</tbody></table></div>
    <p class="text-xs text-gray-500 mt-2">${ec ? 'Cliquez sur une place pour échanger ou déplacer l’étudiant, sur 🚫 pour le noter absent sur la demi-journée. ' : ''}<span class="ex-pc chg" style="cursor:default">orange</span> = place différente de la première de la semaine.</p>
    ${absS.length ? `<div class="mt-2"><b class="text-xs" style="color:#b91c1c">Absents toute la semaine :</b> ${absS.map(e => `<span class="ex-chip" style="background:#fee2e2;color:#7f1d1d">${esc(nomTri(e.nom))}${X.ecriture ? `<button title="Rétablir" onclick="EXSIM.absBascule(${pcArg(e)})">↺</button>` : ''}</span>`).join('')}</div>` : ''}</div>
  ${vBureaux()}
  <div class="ex-card"><h3>⬇ Imprimer pour ${esc(c)}</h3><button class="ex-b ora" onclick="EXSIM.pcPdf()">⬇ Plans de la classe (PDF)</button>
    <details class="mt-3" ${X.pcAutre ? 'open' : ''} ontoggle="EXSIM.pcOpt('pcAutre',this.open)"><summary class="text-xs font-bold cursor-pointer" style="color:#1A4E8A">Autres étiquettes : une par étudiant, autres papiers</summary><div class="flex gap-2 flex-wrap items-center mt-2">
    <select style="width:auto;height:36px;font-size:12.5px" onchange="EXSIM.pcOpt('pcFmt',+this.value)">${Object.keys(ETIQ).map(k => `<option value="${k}" ${+k === f ? 'selected' : ''}>${ETIQ[k][0]}</option>`).join('')}</select>
    <select style="width:auto;height:36px;font-size:12.5px" onchange="EXSIM.pcOpt('pcEtMode',this.value)"><option value="place" ${m === 'place' ? 'selected' : ''}>Une étiquette par place occupée</option><option value="demi" ${m === 'demi' ? 'selected' : ''}>Une étiquette par demi-journée</option></select>
    <label class="text-xs font-bold" style="display:flex;gap:6px;align-items:center"><input type="checkbox" style="width:auto" ${X.pcTraits === false ? '' : 'checked'} onchange="EXSIM.pcOpt('pcTraits',this.checked)"> Traits de découpe</label>
    <button class="ex-b ora" onclick="EXSIM.pcEtiquettes(false)">🏷️ Étiquettes ${esc(c)}</button><button class="ex-b" onclick="EXSIM.pcEtiquettes(true)">🏷️ Toutes les classes</button></div>
    <p class="text-xs text-gray-500 mt-2">« Par place occupée » : un étudiant qui garde sa place n’a qu’une étiquette pour toute la semaine. Les étiquettes sortent dans l’ordre des salles puis des places. Imprimez à 100 %, sans mise à l’échelle.</p></details></div>
  <div class="flex gap-2 flex-wrap items-center mb-3"><span class="text-xs font-black uppercase text-gray-400">Plans</span><button class="ex-b sm ${X.pcJour == null ? 'pri' : ''}" onclick="EXSIM.pcJour(null)">Toute la semaine</button>${jours.map(j => `<button class="ex-b sm ${X.pcJour === j ? 'pri' : ''}" onclick="EXSIM.pcJour(${j})">${esc(libJour(j))}</button>`).join('')}${ec ? '<span class="text-xs text-gray-500">Glissez un étudiant pour changer sa place, cliquez pour le menu.</span>' : ''}</div><div style="display:flex;flex-wrap:wrap;gap:16px;align-items:flex-start">${plans}</div>`;
}
function pcRetablir(cle, i) { const k = X._pcE[i]; if (k != null && X.ecriture) edtAbsRet(cle + k); }
// Reprend les places d'une demi-journée sur toutes les autres de la classe, quand la même salle y est utilisée
function pcMemePlaces() {
  if (!X.ecriture || pcOptim()) return;
  const c = X.pcClasse, CR = pcCreneaux(c), ref = pcRef(CR), EP = edtPl(); if (!ref) return;
  const voulu = {}; ref.G.forEach(({ g }) => (g.places || []).filter(p => p.classe === c).forEach(p => { voulu[cleE(p, p)] = { salle: g.salleId, s: p.s }; }));
  let ok = 0, non = 0; const touches = new Set();
  CR.filter(x => x !== ref).forEach(x => {
    const T = grpSrc().filter(g => pjDe(g) === x.cle), salles = new Set(T.map(g => g.salleId)), pos = {}, occ = {}, cl = {};
    T.forEach(g => (g.places || []).forEach(p => { const k = cleE(p, p); pos[k] = { salle: g.salleId, s: p.s }; occ[g.salleId + '|' + p.s] = k; cl[k] = p.classe; }));
    Object.keys(pos).filter(k => cl[k] === c).forEach(k => { const v = voulu[k]; if (!v) return; if (!salles.has(v.salle)) { non++; return; }
      const a = pos[k], ka = a.salle + '|' + a.s, kv = v.salle + '|' + v.s; ok++; if (ka === kv) return;
      const o = occ[kv]; pos[k] = v; occ[kv] = k; if (o) { pos[o] = a; occ[ka] = o; if (cl[o] !== c) touches.add(o); } else delete occ[ka]; });
    Object.keys(EP.siege).filter(y => y.startsWith(x.cle)).forEach(y => delete EP.siege[y]);
    Object.keys(pos).forEach(k => { EP.salle[x.cle + k] = pos[k].salle; EP.siege[x.cle + pos[k].salle + '|' + k] = pos[k].s; });
  });
  X.edtG = null; srcPlan('edt'); modifie(); garderScroll();
  msg(`Places reprises : ${ok}${non ? ` · ${non} non reprise(s), la salle n’est pas utilisée ce jour-là` : ''}${touches.size ? ` · ${touches.size} étudiant(s) d’une autre classe déplacé(s)` : ''}. Pensez à enregistrer.`, !non);
}
// PDF de la classe : récapitulatif des places puis un plan par demi-journée et par salle
async function pcPdf() {
  const c = X.pcClasse, CR = pcCreneaux(c), E = pcEtudiants(c, CR);
  try {
    const { doc, lg } = await pdfNouveau(), F = await pdfPolice(doc); doc.__F = F;
    const larg = (PW - 2 * MX - 70) / Math.max(1, CR.length);
    pdfSection(doc, TOP + 4, { titre: 'Places de la semaine — ' + c, sous: E.length + ' étudiant(s)', coul: couleur(c), cols: ['Étudiant'].concat(CR.map(x => libJour(x.jour) + '\n' + demiCourt(x.demi))),
      rows: E.map(e => [nomTri(e.nom)].concat(CR.map(x => { const p = pcPos(x, e.cle); return !p ? '—' : p.t === 'abs' ? 'Absent' : p.t === 'sans' ? 'Sans place' : 'Salle ' + salle(p.g.salleId).num + ' · place ' + (p.s + 1); }))), couleurs: E.map(() => couleur(c)), vide: 'Aucun étudiant.' },
      { styles: { font: F, fontSize: CR.length > 6 ? 7 : 8.4, cellPadding: { top: 1.6, bottom: 1.6, left: 2.6, right: 1.5 }, lineColor: [221, 228, 238], lineWidth: 0.2, textColor: [14, 26, 43], valign: 'middle' }, columnStyles: Object.assign({ 0: { cellWidth: 70, fontStyle: 'bold' } }, ...CR.map((_, i) => ({ [i + 1]: { cellWidth: larg, halign: 'center' } }))) });
    X.focClasse = c;
    CR.forEach(x => x.G.forEach(({ g }) => { doc.addPage();
      const autres = [...new Set(g.parts.map(p => p.classe))].filter(y => y !== c);
      const y = pdfTitreSection(doc, TOP + 4, { titre: `${libJour(x.jour)} ${demiCourt(x.demi)} — Salle ${salle(g.salleId).num}`, coul: couleur(c), sous: c + ' · ' + x.eps.map(e => (e.matiere || 'Épreuve') + ' ' + e.debut + '–' + e.fin).join(' · ') + ' · Surveillance : ' + nomsSurv(g.surv || [], g) + (autres.length ? ' · En gris : ' + autres.join(', ') : '') });
      pdfPlanSalle(doc, g, y + 2, 128); }));
    X.focClasse = null; pdfHabiller(doc, lg, 'Plans de classe — ' + c, F); doc.save(nomFichier('plans ' + c, 'pdf')); msg('PDF téléchargé ✓');
  } catch (e) { X.focClasse = null; msg('Export PDF impossible : ' + e.message, false); }
}
function pcListeEtiquettes(L) { // une étiquette par place occupée (ou par demi-journée)
  const out = [];
  L.forEach(c => { const CR = pcCreneaux(c); pcEtudiants(c, CR).forEach(e => { const M = {};
    CR.forEach(x => { const p = pcPos(x, e.cle); if (!p || p.t !== 'place') return; const k = p.g.salleId + '|' + p.s + (X.pcEtMode === 'demi' ? '|' + x.cle : '');
      const siennes = new Set((p.g.places || []).filter(q => cleE(q, q) === e.cle).map(q => q.epId));
      (M[k] = M[k] || { e, classe: c, salleId: p.g.salleId, s: p.s, cr: [] }).cr.push({ x, eps: x.eps.filter(q => siennes.has(q.id)) }); });
    out.push(...Object.values(M)); }); });
  const ord = z => z.cr[0].x.jour * 2 + (z.cr[0].x.demi === 'matin' ? 0 : 1);
  return out.sort((a, b) => (X.pcEtMode === 'demi' ? ord(a) - ord(b) : 0) || salle(a.salleId).num.localeCompare(salle(b.salleId).num, 'fr', { numeric: true }) || a.s - b.s || ord(a) - ord(b));
}
async function pcEtiquettes(toutes) {
  const L = pcListeEtiquettes(toutes ? pcClasses() : [X.pcClasse]); if (!L.length) { msg('Aucune place attribuée : rien à imprimer.', false); return; }
  try {
    msg('Préparation des étiquettes…'); const J = await libPdf(), doc = new J({ orientation: 'portrait', unit: 'mm', format: 'a4' }), F = await pdfPolice(doc);
    const [, nc, nl, w, h, mx, my, gx] = ETIQ[X.pcFmt || 14], pt = 0.3528;
    const tx = v => F === 'PJS' ? String(v || '').replace(/[^\u0020-\u024F\u2013\u2014\u2018\u2019\u2026]/g, '') : pdfT(v);
    const ligne = (v, x, y, larg, t, gras, coul) => { doc.setFont(F, gras ? 'bold' : 'normal'); let q = t; doc.setFontSize(q); v = tx(v); while (q > 5 && doc.getTextWidth(v) > larg) doc.setFontSize(q -= 0.5);
      while (v.length > 4 && doc.getTextWidth(v) > larg) v = v.replace(/…?$/, '').slice(0, -1) + (F === 'PJS' ? '…' : ''); doc.setTextColor(...coul); doc.text(v, x, y); };
    L.forEach((z, i) => { const n = i % (nc * nl); if (i && !n) doc.addPage();
      const x = mx + (n % nc) * (w + gx), y = my + Math.floor(n / nc) * h, k = couleur(z.classe), gr = Math.min(1.5, h / 38), bx = 17 * Math.min(1.35, gr), px = x + 7, W = w - 7 - bx - 6;
      if (X.pcTraits !== false) { doc.setDrawColor(203, 213, 225); doc.setLineWidth(0.15); doc.setLineDashPattern([1, 1], 0); doc.rect(x, y, w, h, 'S'); doc.setLineDashPattern([], 0); }
      doc.setFillColor(...RGB(k)); doc.roundedRect(x + 3, y + 4, 1.6, h - 8, 0.8, 0.8, 'F');
      doc.setFillColor(...melange(k, 0.15)); doc.roundedRect(x + w - bx - 3.5, y + 4, bx, bx, 2, 2, 'F');   // numéro de place
      doc.setFont(F, 'bold'); doc.setFontSize(5.6 * gr); doc.setTextColor(...fonce(k)); doc.text('PLACE', x + w - 3.5 - bx / 2, y + 4 + bx * 0.27, { align: 'center' });
      doc.setFontSize(19 * gr); doc.text(String(z.s + 1), x + w - 3.5 - bx / 2, y + 4 + bx * 0.78, { align: 'center' });
      const nom = nomTri(z.e.nom).split(' '), NOM = nom.filter(m => m === m.toUpperCase() && /[A-ZÀ-Þ]/.test(m)).join(' ') || nomTri(z.e.nom), pre = NOM === nomTri(z.e.nom) ? '' : nom.filter(m => m !== m.toUpperCase()).join(' ');
      let yy = y + 4 + 13 * gr * pt; doc.setFont(F, 'bold'); doc.setFontSize(14 * gr);
      const lg0 = doc.getTextWidth(tx(NOM)), cp = lg0 > W * 1.35 ? (m => { let b = -1; m.split('').forEach((ch, q) => { if ((ch === ' ' || ch === '-') && Math.abs(q - m.length / 2) < Math.abs(b - m.length / 2)) b = q; }); return b; })(NOM) : -1;   // nom très long : deux lignes
      if (cp > 0) { yy -= 3 * gr * pt; ligne(NOM.slice(0, cp + 1).trim(), px, yy, W, 10 * gr, true, [15, 23, 42]); yy += 11 * gr * pt; ligne(NOM.slice(cp + 1), px, yy, W, 10 * gr, true, [15, 23, 42]); yy -= 1.5 * gr * pt; } else ligne(NOM, px, yy, W, 14 * gr, true, [15, 23, 42]); yy += 12 * gr * pt * 1.25; if (pre) { ligne(pre, px, yy, W, 11.5 * gr, false, [15, 23, 42]); yy += 11 * gr * pt * 1.25; }
      ligne(z.classe + ' · Salle ' + salle(z.salleId).num, px, yy, W, 9 * gr, true, fonce(k)); yy = Math.max(yy + 2.2 * gr, y + 4 + bx + 1.5);
      const D = z.cr.map(q => libJour(q.x.jour) + ' ' + demiCourt(q.x.demi) + ' : ' + q.eps.map(e => (e.matiere || 'Épreuve') + ' ' + e.debut + '–' + e.fin).join(', ')), place = y + h - 3 - yy;
      let t = 7.6 * gr; while (t > 4.6 && D.length * t * pt * 1.3 > place) t -= 0.2; const max = Math.max(1, Math.floor(place / (t * pt * 1.3) + 0.01)), V = D.length > max ? D.slice(0, max - 1).concat('+ ' + (D.length - max + 1) + ' autre(s) demi-journée(s)') : D;
      V.forEach((v, q) => ligne(v, px, yy + (q + 0.85) * t * pt * 1.3, w - 11, t, false, [71, 85, 105]));
    });
    doc.save(nomFichier('étiquettes ' + (toutes ? 'toutes classes' : X.pcClasse), 'pdf')); msg(`${L.length} étiquette(s) prête(s) ✓`);
  } catch (e) { msg('Étiquettes impossibles : ' + e.message, false); }
}
/* ----- Étiquettes de bureau : une étiquette par place, toutes classes, matin (bleu) + après-midi (orange) -----
   Papier : TownStix A4-24 (3 × 8, étiquettes jointives). La fiche annonce 36 mm, le dessin du fabricant ~36,5 mm :
   grille centrée sur la feuille et contenu en retrait, valable dans les deux cas ; réglage fin mémorisé sur le poste. */
const BUR = { nc: 3, nl: 8, w: 70, h: 36.5, n: 24 }, BCOL = { matin: '#1d4ed8', aprem: '#c2410c' };
const burReg = () => { let o = {}; try { o = JSON.parse(localStorage.getItem('hecg_exsim_etiq') || '{}'); } catch (e) {} return { dx: +o.dx || 0, dy: +o.dy || 0, h: +o.h || BUR.h }; };
function burRegle(k, v) { const o = burReg(); o[k] = Math.max(k === 'h' ? 34 : -8, Math.min(k === 'h' ? 37.1 : 8, parseFloat(String(v).replace(',', '.')) || (k === 'h' ? BUR.h : 0))); try { localStorage.setItem('hecg_exsim_etiq', JSON.stringify(o)); } catch (e) {} garderScroll(); }
// Étiquettes à coller : { salleId, s, jours, matin:{e,cr}, aprem:{e,cr}, pose (1er jour), dessus (recouvre une étiquette déjà posée) }
// Ordre du lot : 'salle' (une planche par salle), 'alpha' (une étiquette par étudiant et par place, de A à Z), 'pose' (jour, puis salle)
const burJours = () => [...new Set(pcGroupes().filter(g => (g.places || []).length).map(g => +g.jour))].sort((a, b) => a - b);
const burJour = () => X.burJour != null && burJours().includes(+X.burJour) ? +X.burJour : null;   // jour choisi, ou null = toute la semaine
const burOrdre = () => { const o = X.burOrdre || 'salle'; return o === 'pose' && burJour() != null ? 'salle' : o; };
function burEtiquettes(alpha = burOrdre() === 'alpha', semaine = X.burMode !== 'jour', jour = burJour()) {
  const J = {}, deb = p => { const e = S().epreuves.find(x => x.id === p.epId); return e || {}; };
  pcGroupes().filter(g => jour == null || +g.jour === jour).forEach(g => (g.places || []).forEach(p => { const k = g.salleId + '|' + p.s, d = demiG(g), j = ((J[k] = J[k] || { salleId: g.salleId, s: p.s, jours: {} }).jours[g.jour] = J[k].jours[g.jour] || {});
    const x = j[d] = j[d] || { cle: cleE(p, p), nom: p.nom, classe: p.classe, eps: [] }; const e = deb(p); if (x.cle === cleE(p, p) && e.id && !x.eps.some(y => y.id === e.id)) x.eps.push(e); }));
  const out = [], ns = (a, b) => salle(a.salleId).num.localeCompare(salle(b.salleId).num, 'fr', { numeric: true }) || String(a.salleId).localeCompare(String(b.salleId));
  if (alpha) {
    Object.values(J).forEach(pl => { const L = {};
      Object.keys(pl.jours).map(Number).sort((a, b) => a - b).forEach(j => ['matin', 'aprem'].forEach(d => { const q = pl.jours[j][d]; if (!q) return; const k = q.cle + (semaine ? '' : '|' + j);
        const z = L[k] = L[k] || { salleId: pl.salleId, s: pl.s, jours: [], pose: j, nom: nomTri(q.nom), classe: q.classe }; if (!z.jours.includes(j)) z.jours.push(j);
        z[d] = z[d] || { cle: q.cle, nom: q.nom, classe: q.classe, cr: [] }; z[d].cr.push({ jour: j, eps: q.eps.sort((a, b) => h2m(a.debut) - h2m(b.debut)) }); }));
      const V = Object.values(L); V.forEach(z => { z.dessus = V.some(y => y.pose < z.pose); }); out.push(...V); });
    return out.sort((a, b) => a.nom.localeCompare(b.nom, 'fr', { sensitivity: 'base' }) || a.classe.localeCompare(b.classe, 'fr') || a.pose - b.pose || ns(a, b) || a.s - b.s);
  }
  Object.values(J).forEach(pl => { const L = [];
    Object.keys(pl.jours).map(Number).sort((a, b) => a - b).forEach(j => { const Q = pl.jours[j], va = z => ['matin', 'aprem'].every(d => !Q[d] || !z[d] || z[d].cle === Q[d].cle);
      let z = semaine ? L.find(va) : null;   // même bureau, mêmes occupants : l'étiquette sert pour plusieurs jours
      if (!z) L.push(z = { salleId: pl.salleId, s: pl.s, jours: [], pose: j, dessus: L.length > 0 });
      z.jours.push(j); ['matin', 'aprem'].forEach(d => { if (!Q[d]) return; z[d] = z[d] || { cle: Q[d].cle, nom: Q[d].nom, classe: Q[d].classe, cr: [] }; z[d].cr.push({ jour: j, eps: Q[d].eps.sort((a, b) => h2m(a.debut) - h2m(b.debut)) }); }); });
    out.push(...L); });
  return out.sort((a, b) => (burOrdre() === 'salle' ? ns(a, b) || a.pose - b.pose : a.pose - b.pose || ns(a, b)) || a.s - b.s);
}
// Suivi de l'impression : S().burImp = { date, alpha, sem (type d'étiquettes imprimées), L: ['salle|place|empreinte'] } → étiquettes modifiées depuis, places à décoller
function burCle(z) { const t = JSON.stringify([salle(z.salleId).num, z.s, ['matin', 'aprem'].map(d => z[d] ? [z[d].nom, z[d].classe, z[d].cr.map(c => [dateJour(c.jour), c.jour, c.eps.map(e => [e.matiere, e.debut, e.fin])])] : 0)]);
  let h = 5381; for (let i = 0; i < t.length; i++) h = (h * 33 ^ t.charCodeAt(i)) >>> 0; return z.salleId + '|' + z.s + '|' + h.toString(36); }
// S().burImp = lot de la semaine ; S().burImpJ[jour] = lot imprimé pour un seul jour
function burSuivi(jour = burJour()) { // comparaison avec le même type d'étiquettes que celles imprimées : changer l'ordre ne périme rien
  const I = jour == null ? S().burImp : (S().burImpJ || {})[jour]; if (!I || !Array.isArray(I.L)) return null; const sem = I.sem != null ? I.sem : X.burMode !== 'jour', L = burEtiquettes(!!I.alpha, sem, jour);
  const imp = new Set(I.L), act = new Set(L.map(burCle)), pl = k => k.slice(0, k.lastIndexOf('|')), neuves = L.filter(z => !imp.has(burCle(z))), reste = {};
  // étiquettes imprimées devenues inutiles et non recouvertes par une nouvelle à la même place
  I.L.filter(k => !act.has(k)).forEach(k => { reste[pl(k)] = (reste[pl(k)] || 0) + 1; }); neuves.forEach(z => { const k = z.salleId + '|' + z.s; if (reste[k]) reste[k]--; });
  const vides = Object.keys(reste).filter(k => reste[k] > 0).map(p => { const i = p.lastIndexOf('|'); return { salleId: p.slice(0, i), s: +p.slice(i + 1) }; });
  return { date: I.date, alpha: !!I.alpha, sem, jour, L, neuves, vides };
}
function burMarquer(L, alpha, sem, jour) { if (!X.ecriture) return; const libre = !X.dirty, lot = { date: new Date().toISOString(), alpha, sem, L: L.map(burCle) };
  if (jour == null) { S().burImp = lot; S().burImpJ = {}; } else { const M = S().burImpJ = Object.assign({}, S().burImpJ, { [jour]: lot }), I = S().burImp; if (I && burJours().every(j => M[j])) S().burImp = null; }   // tous les jours réimprimés : le lot de la semaine ne compte plus
  modifie(); garderScroll(); if (libre && X.id) enregistrer(); }
const quandImp = d => { const x = new Date(d); return x.toLocaleDateString('fr-FR') + ' à ' + x.toLocaleTimeString('fr-FR', { hour: '2-digit', minute: '2-digit' }); };
const videsTxt = V => { const M = {}; V.forEach(v => (M[salle(v.salleId).num] = M[salle(v.salleId).num] || []).push(v.s + 1)); return Object.keys(M).map(n => 'salle ' + n + ', place' + (M[n].length > 1 ? 's ' : ' ') + M[n].sort((a, b) => a - b).join(', ')).join(' ; '); };
// Rappel affiché avec les plans (emploi du temps et optimisation)
function vBurRappel() {
  const LQ = [null].concat(Object.keys(S().burImpJ || {}).map(Number).sort((a, b) => a - b)).map(j => burSuivi(j)).filter(Q => Q && Q.neuves.length + Q.vides.length); if (!LQ.length) return '';
  return `<div class="ex-warn" style="margin-bottom:12px">🏷️ Les plans ont changé depuis l’impression des étiquettes. ${LQ.map(Q => `<div style="margin-top:4px">${Q.jour == null ? 'Toute la semaine' : esc(libJour(Q.jour))} : <b>${Q.neuves.length} à réimprimer</b>${Q.vides.length ? `, ${Q.vides.length} à décoller` : ''}. <button class="ex-b sm" onclick="EXSIM.burVoir(${Q.jour})">Voir les étiquettes</button></div>`).join('')}</div>`;
}
function burVoir(jour) { if (jour !== undefined) X.burJour = jour; X.planMode = 'classe'; if (!vueEDT()) onglet('plans'); else rendreCorps(); setTimeout(() => { const e = $('exBur'); if (e) e.scrollIntoView({ behavior: 'smooth', block: 'start' }); }, 60); }
// Répartition sur les planches : nouvelle planche à chaque salle ; à la suite pour l'ordre alphabétique
function burPlanches(L, suite) {
  const P = []; let c = null, kc = '';
  L.forEach(z => { const o = burOrdre(), k = o === 'alpha' ? '' : o === 'salle' ? z.salleId : z.pose + '|' + z.salleId; if (!c || c.length >= BUR.n || (!suite && (o !== 'pose' || X.burSuite !== true) && k !== kc)) P.push(c = []); kc = k; c.push(z); });
  return P;
}
const burSans = () => { const vu = new Set(); pcGroupes().filter(g => burJour() == null || +g.jour === burJour()).forEach(g => (g.restants || []).forEach(p => vu.add(cleE(p, p)))); return vu.size; };
function vBureaux() {
  const L = burEtiquettes(), P = burPlanches(L), R = burReg(), sem = X.burMode !== 'jour', deux = L.filter(z => z.matin && z.aprem && z.matin.cle !== z.aprem.cle).length, sans = burSans(), poses = [...new Set(L.map(z => z.pose))];
  const Q = burSuivi(), nq = Q ? Q.neuves.length : 0, ordre = burOrdre(), jr = burJour(), parS = {}; if (ordre === 'salle') L.forEach(z => { parS[z.salleId] = (parS[z.salleId] || 0) + 1; });
  const grandes = Object.keys(parS).filter(k => parS[k] > BUR.n);
  const puce = (c, t) => `<span style="display:inline-flex;align-items:center;gap:5px"><span style="width:12px;height:12px;border-radius:3px;background:${c}"></span>${t}</span>`;
  return `<div class="ex-card" id="exBur" style="border-color:#F26522"><h3>🏷️ Étiquettes de toute la simulation</h3>
    <div class="flex gap-2 flex-wrap items-center text-sm" style="margin-bottom:10px"><b>Jour :</b>${[[null, 'Toute la semaine']].concat(burJours().map(j => [j, libJour(j)])).map(o => `<button class="ex-b sm${jr === o[0] ? ' ora' : ''}" aria-pressed="${jr === o[0]}" onclick="EXSIM.pcOpt('burJour',${o[0]},1)">${esc(o[1])}</button>`).join('')}</div>
    <p class="text-sm" style="margin:0 0 10px;line-height:1.6">Papier TownStix A4-24 (3 × 8). ${ordre === 'alpha' ? `Une étiquette par étudiant et par place, de A à Z : ${puce(BCOL.matin, '<b>matin</b> en bleu')} et ${puce(BCOL.aprem, '<b>après-midi</b> en orange')}. Deux étudiants qui partagent un bureau ont chacun leur étiquette.` : `Une étiquette par place : ${puce(BCOL.matin, 'l’étudiant du <b>matin</b> en bleu')} et ${puce(BCOL.aprem, 'celui de l’<b>après-midi</b> en orange')}, sur la même étiquette s’ils partagent la place.`}</p>
    <div class="flex gap-2 flex-wrap items-center text-sm" style="margin-bottom:12px"><b>Imprimer :</b>${[['salle', '🚪 Par salle (1 feuille par salle)'], ['alpha', '🔤 Par ordre alphabétique'], ['pose', '📅 Par jour, puis par salle']].filter(o => jr == null || o[0] !== 'pose').map(o => `<button class="ex-b sm${ordre === o[0] ? ' ora' : ''}" aria-pressed="${ordre === o[0]}" onclick="EXSIM.pcOpt('burOrdre','${o[0]}',1)">${o[1]}</button>`).join('')}</div>
    <div class="flex gap-2 flex-wrap items-center text-sm" style="margin-bottom:12px"><span class="ex-chip" style="margin:0"><b>${L.length}</b>&nbsp;étiquettes</span><span class="ex-chip" style="margin:0"><b>${P.length}</b>&nbsp;planches</span>${ordre === 'alpha' ? '' : `<span class="ex-chip" style="margin:0"><b>${deux}</b>&nbsp;à deux étudiants</span>`}<span class="ex-chip" style="margin:0"><b>${poses.length}</b>&nbsp;pose(s) : ${poses.map(j => esc(libJour(j))).join(', ')}</span></div>
    ${grandes.length ? `<div class="ex-warn" style="margin-bottom:12px">Plus de 24 étiquettes, donc plusieurs feuilles : ${grandes.map(k => `salle ${esc(salle(k).num)} (${parS[k]} étiquettes, ${Math.ceil(parS[k] / BUR.n)} feuilles)`).join(', ')}.${jr == null ? ' Pour en réduire le nombre, choisissez un jour, ou donnez aux étudiants les mêmes places toute la semaine (« Mêmes places que », dans les plans par classe).' : ''}</div>` : ''}
    ${sans ? `<div class="ex-warn" style="margin-bottom:12px">⚠ ${sans} étudiant(s) sans place : ils n’ont pas d’étiquette.</div>` : ''}
    <p class="text-xs text-gray-500" style="margin:0 0 10px">Les étiquettes suivent les plans en temps réel${S().optim ? ` — plans utilisés : <b>${pcOptim() ? 'après optimisation' : 'emploi du temps'}</b> (les derniers modifiés)` : ''}.</p>
    ${Q ? nq || Q.vides.length ? `<div class="ex-warn" style="margin-bottom:12px"><b>Plans modifiés depuis l’impression du ${esc(quandImp(Q.date))}.</b><br>${nq ? `${nq} étiquette(s) à réimprimer et à coller par-dessus l’ancienne. <button class="ex-b sm ora" onclick="EXSIM.burPdf(true)">🏷️ Imprimer seulement les étiquettes modifiées (${nq})</button>` : ''}${Q.vides.length ? `<br>Étiquette devenue inutile, à décoller ou à ne pas coller : ${esc(videsTxt(Q.vides))}.${nq ? '' : ' <button class="ex-b sm" onclick="EXSIM.burFait()">✓ C’est fait</button>'}` : ''}</div>` : `<p class="text-xs" style="margin:0 0 10px;color:#047857;font-weight:700">✓ À jour avec l’impression du ${esc(quandImp(Q.date))}</p>` : ''}
    <div class="flex gap-2 flex-wrap items-center"${jr == null ? '' : ' style="display:none"'}><select style="width:auto;height:36px;font-size:12.5px" onchange="EXSIM.pcOpt('burMode',this.value,1)"><option value="semaine" ${sem ? 'selected' : ''}>Pour la semaine (le moins d’étiquettes)</option><option value="jour" ${sem ? '' : 'selected'}>Jour par jour (à recoller chaque jour)</option></select>
      ${ordre === 'pose' ? `<label class="text-xs font-bold" style="display:flex;gap:6px;align-items:center"><input type="checkbox" style="width:auto" ${X.burSuite ? '' : 'checked'} onchange="EXSIM.pcOpt('burSuite',!this.checked,1)"> Nouvelle planche à chaque salle</label>` : ''}</div>
    <div class="flex gap-2 flex-wrap items-center mt-3"><button class="ex-b ora" onclick="EXSIM.burPdf()">🏷️ Étiquettes (PDF)</button><button class="ex-b" onclick="EXSIM.burPose()">🗺️ Feuille de pose (PDF)</button><button class="ex-b" onclick="EXSIM.burTest()">🎯 Page de test</button></div>
    <details class="mt-3"><summary class="text-xs font-bold cursor-pointer" style="color:#1A4E8A">Réglage de l’imprimante, si l’impression est décalée</summary><div class="flex gap-3 flex-wrap items-center text-xs mt-2">
      <label>Vers la droite (mm) <input type="number" step="0.5" style="width:70px" value="${R.dx}" onchange="EXSIM.burRegle('dx',this.value)"></label><label>Vers le bas (mm) <input type="number" step="0.5" style="width:70px" value="${R.dy}" onchange="EXSIM.burRegle('dy',this.value)"></label><label>Hauteur d’une étiquette (mm) <input type="number" step="0.1" style="width:76px" value="${R.h}" onchange="EXSIM.burRegle('h',this.value)"></label></div></details>
    <p class="text-xs text-gray-500 mt-2">Imprimez à 100 % (« Taille réelle »). ${ordre === 'alpha' ? 'Les étiquettes sont rangées par nom ; la salle et la place sont indiquées sur chacune.' : `Les étiquettes suivent ${ordre === 'salle' ? 'la salle, le jour de pose' : 'le jour de pose, la salle'} puis le numéro de place : il suffit de les décoller de gauche à droite, ligne par ligne.`}</p></div>`;
}
const burXY = (n, R) => ({ x: (n % 3) * BUR.w + R.dx, y: (297 - R.h * BUR.nl) / 2 + Math.floor(n / 3) * R.h + R.dy });
async function burPdf(modif) {
  const Q0 = modif === true && burSuivi(), T = Q0 ? Q0.L : burEtiquettes(), L = Q0 ? Q0.neuves : T, alpha = Q0 ? Q0.alpha : burOrdre() === 'alpha', sem = Q0 ? Q0.sem : X.burMode !== 'jour', jour = burJour(); if (!L.length) { msg('Aucune place attribuée : rien à imprimer.', false); return; }
  try {
    msg('Préparation des étiquettes…'); const J = await libPdf(), doc = new J({ orientation: 'portrait', unit: 'mm', format: 'a4' }), F = await pdfPolice(doc), R = burReg(), P = burPlanches(L, !!Q0), pt = 0.3528;
    const tx = v => F === 'PJS' ? String(v || '').replace(/[^\u0020-\u024F\u2013\u2014\u2018\u2019\u2026]/g, '') : pdfT(v);
    const ecrit = (v, x, y, larg, t, gras, coul, min) => { v = tx(v); doc.setFont(F, gras ? 'bold' : 'normal'); let q = t; doc.setFontSize(q); while (q > (min || 5) && doc.getTextWidth(v) > larg) doc.setFontSize(q -= 0.25);
      while (v.length > 4 && doc.getTextWidth(v) > larg) v = v.replace(/…?$/, '').slice(0, -1) + (F === 'PJS' ? '…' : ''); doc.setTextColor(...coul); doc.text(v, x, y); return q; };
    const court = j => JOURS[j].slice(0, 3) + '. ' + String(dateJour(j)).slice(0, 2), noir = [15, 23, 42], gris = [71, 85, 105];
    const quand = cr => cr.length === 1 ? cr[0].eps.map(e => (e.matiere || 'Épreuve') + ' ' + e.debut + '–' + e.fin).join(' · ') : cr.map(c => court(c.jour) + ' : ' + c.eps.map(e => e.matiere || 'Épreuve').join(' + ')).join(' · ');
    const jours = cr => cr.length === 1 ? libJour(cr[0].jour) : cr.length > 2 ? cr.map(c => JOURS[c.jour].slice(0, 3).toLowerCase()).join(', ') : cr.map(c => court(c.jour)).join(', ');
    P.forEach((pl, i) => { if (i) doc.addPage(); pl.forEach((z, n) => {
      const o = burXY(n, R), x = o.x + 5, y = o.y + 2.6, W = BUR.w - 10, H = R.h - 5.2, NB = 13.5, xx = x + NB, wt = W - NB - 4;
      const memes = z.matin && z.aprem && z.matin.cle === z.aprem.cle && z.jours.every(j => z.matin.cr.some(c => c.jour === j) && z.aprem.cr.some(c => c.jour === j));
      const blocs = memes ? [{ q: z.matin, t: 'MATIN + APRÈS-MIDI', c: BCOL.matin, cr: null }] : ['matin', 'aprem'].filter(d => z[d]).map(d => ({ q: z[d], t: d === 'matin' ? 'MATIN' : 'APRÈS-MIDI', c: BCOL[d] }));
      // repère de pose : salle et place
      doc.setFillColor(15, 23, 42); doc.roundedRect(x, y, NB - 1.2, H, 1.6, 1.6, 'F'); doc.setTextColor(255, 255, 255); const cx = x + (NB - 1.2) / 2, centre = (v, yy, t, g) => { v = tx(v); doc.setFont(F, g ? 'bold' : 'normal'); doc.setFontSize(t); while (t > 5 && doc.getTextWidth(v) > NB - 2.6) doc.setFontSize(t -= 0.5); doc.text(v, cx, yy, { align: 'center' }); };
      centre('SALLE', y + 4.6, 5.5); centre(salle(z.salleId).num, y + 10.2, 13, true); doc.setDrawColor(148, 163, 184); doc.setLineWidth(0.2); doc.line(x + 2.4, y + H / 2, x + NB - 3.6, y + H / 2); centre('PLACE', y + H / 2 + 5, 5.5); centre(String(z.s + 1), y + H / 2 + 12.2, 19, true);
      const gap = blocs.length > 1 ? 1 : 0, hb = (H - gap) / blocs.length;
      blocs.forEach((b, q) => { const yb = y + q * (hb + gap), seul = blocs.length === 1, mi = memes && true;
        if (mi) { doc.setFillColor(...melange(BCOL.matin, 0.16)); doc.roundedRect(xx, yb, W - NB, hb, 1.6, 1.6, 'F'); doc.setFillColor(...RGB(BCOL.matin)); doc.rect(xx, yb, 1.5, hb / 2, 'F'); doc.setFillColor(...RGB(BCOL.aprem)); doc.rect(xx, yb + hb / 2, 1.5, hb / 2, 'F'); }
        else { doc.setFillColor(...melange(b.c, 0.16)); doc.roundedRect(xx, yb, W - NB, hb, 1.6, 1.6, 'F'); doc.setFillColor(...RGB(b.c)); doc.rect(xx, yb, 1.5, hb, 'F'); }
        const px = xx + 3, nom = nomTri(b.q.nom), M = nom.split(' '), NOM = M.filter(m => m === m.toUpperCase() && /[A-ZÀ-Þ]/.test(m)).join(' ') || nom, pre = NOM === nom ? '' : M.filter(m => !(m === m.toUpperCase() && /[A-ZÀ-Þ]/.test(m))).join(' ');
        const cr = mi ? z.jours.map(j => ({ jour: j, eps: [].concat(...['matin', 'aprem'].map(d => (z[d].cr.find(c => c.jour === j) || { eps: [] }).eps)) })) : b.q.cr, lg = b.t + ' · ' + jours(cr);
        if (!seul) { ecrit(lg, px, yb + 3.3, wt, 6, true, RGB(b.c), 4.6);
          doc.setFont(F, 'bold'); doc.setFontSize(11); const un = doc.getTextWidth(tx(NOM + ' ' + pre)) <= wt * 1.3;
          if (un) ecrit(NOM + ' ' + pre, px, yb + 8.2, wt, 11, true, noir, 7.5); else { ecrit(NOM, px, yb + 6.6, wt, 8.6, true, noir, 4.5); ecrit(pre, px, yb + 9.6, wt, 7.6, false, noir); }
          ecrit(b.q.classe + ' · ' + quand(cr), px, yb + hb - 2, wt, 6.6, false, gris, 4.8); }
        else { ecrit(lg, px, yb + 5, wt, 6.8, true, RGB(b.c), 4.8); ecrit(NOM, px, yb + 12.2, wt, 15, true, noir, 5); ecrit(pre, px, yb + 17.4, wt, 11.5, false, noir, 7); ecrit(b.q.classe, px, yb + 22.4, wt, 9, true, RGB(b.c));
          const D = cr.length === 1 ? [quand(cr)] : doc.setFont(F, 'normal') && doc.setFontSize(6.2) && doc.splitTextToSize(tx(quand(cr)), wt); D.slice(0, 2).forEach((v, k) => ecrit(D.length > 2 && k === 1 ? v + ' …' : v, px, yb + 26.2 + k * 2.8, wt, cr.length === 1 ? 7 : 6.2, false, gris, 4.6)); } });
    }); });
    doc.save(nomFichier(Q0 ? 'étiquettes modifiées' + (jour == null ? '' : ' ' + JOURS[jour].toLowerCase()) : 'étiquettes ' + { salle: 'par salle', alpha: 'alphabétique', pose: 'par jour' }[burOrdre()] + (jour == null ? '' : ' ' + JOURS[jour].toLowerCase()), 'pdf')); burMarquer(T, alpha, sem, jour); msg(`${L.length} étiquettes sur ${P.length} planche(s) ✓${Q0 && Q0.vides.length ? ' — à décoller aussi : ' + videsTxt(Q0.vides) : ''}`);
  } catch (e) { msg('Étiquettes impossibles : ' + e.message, false); }
}
// Page de test (papier ordinaire) : à superposer à une planche, devant une fenêtre
async function burTest() {
  try { const J = await libPdf(), doc = new J({ orientation: 'portrait', unit: 'mm', format: 'a4' }), F = await pdfPolice(doc), R = burReg(); doc.setDrawColor(100, 116, 139); doc.setLineWidth(0.2);
    for (let n = 0; n < BUR.n; n++) { const o = burXY(n, R); doc.rect(o.x, o.y, BUR.w, R.h, 'S'); doc.setFont(F, 'bold'); doc.setFontSize(13); doc.setTextColor(26, 78, 138); doc.text(String(n + 1), o.x + 6, o.y + 9);
      if (n === 1) { doc.setFont(F, 'normal'); doc.setFontSize(6.8); doc.setTextColor(71, 85, 105); doc.text(['Imprimez sur papier ordinaire, à 100 %.', 'Superposez à une planche devant une fenêtre :', 'les traits doivent tomber sur les découpes.', 'Sinon, notez l’écart en mm et corrigez-le dans', '« Réglage de l’imprimante ».'].map(v => F === 'PJS' ? v : pdfT(v)), o.x + 6, o.y + 15); } }
    doc.save(nomFichier('test étiquettes', 'pdf')); msg('Page de test téléchargée ✓');
  } catch (e) { msg('Page de test impossible : ' + e.message, false); }
}
// Feuille de pose : ordre des planches, puis un plan par salle avec les places à étiqueter
async function burPose() {
  const L = burEtiquettes(); if (!L.length) { msg('Aucune place attribuée.', false); return; }
  try {
    const { doc, lg } = await pdfNouveau(), F = await pdfPolice(doc), P = burPlanches(L); doc.__F = F; const G = [];
    P.forEach((pl, i) => pl.forEach(z => { let g = G.find(x => x.pose === z.pose && x.salleId === z.salleId); if (!g) G.push(g = { pose: z.pose, salleId: z.salleId, L: [], pl: new Set() }); g.L.push(z); g.pl.add(i + 1); }));
    G.sort((a, b) => a.pose - b.pose || salle(a.salleId).num.localeCompare(salle(b.salleId).num, 'fr', { numeric: true })); G.forEach(g => g.L.sort((a, b) => a.s - b.s || (a.matin ? 0 : 1) - (b.matin ? 0 : 1)));
    pdfSection(doc, TOP + 4, { titre: 'Ordre de pose', sous: `${L.length} étiquettes · ${P.length} planche(s) · ${burOrdre() === 'alpha' ? 'étiquettes rangées par nom' : 'décollez de gauche à droite, ligne par ligne'}`, cols: ['Planche', 'À coller avant', 'Salle', 'Étiquettes', 'Places', 'Remarque'],
      rows: G.map(g => { const d = g.L.filter(z => z.dessus).length; return [[...g.pl].join(', '), libJour(g.pose), 'Salle ' + salle(g.salleId).num, String(g.L.length), [...new Set(g.L.map(z => z.s + 1))].join(', '), d ? d + ' à coller par-dessus une étiquette déjà posée' : '']; }), vide: '—' },
      { styles: { font: F, fontSize: 8.6, cellPadding: { top: 1.8, bottom: 1.8, left: 3, right: 3 }, lineColor: [221, 228, 238], lineWidth: 0.2, textColor: [14, 26, 43] }, columnStyles: { 0: { cellWidth: 24, fontStyle: 'bold' }, 1: { cellWidth: 38 }, 2: { cellWidth: 28, fontStyle: 'bold' }, 3: { cellWidth: 24, halign: 'center' }, 5: { cellWidth: 58 } } });
    G.forEach(g => { doc.addPage(); const y = pdfTitreSection(doc, TOP + 4, { titre: `Salle ${salle(g.salleId).num} — à coller avant ${libJour(g.pose).toLowerCase()}`, sous: `Planche(s) ${[...g.pl].join(', ')} · ${g.L.length} étiquettes · places en couleur = à étiqueter (nom du matin, sinon de l’après-midi)` });
      pdfPlanSalle(doc, { salleId: g.salleId, pose: true, parts: [], places: g.L.map(z => { const q = z.matin || z.aprem; return { s: z.s, id: 'pose' + z.s, nom: q.nom, classe: q.classe }; }) }, y + 2, 128); });
    pdfHabiller(doc, lg, 'Feuille de pose des étiquettes', F); doc.save(nomFichier('feuille de pose' + (burJour() == null ? '' : ' ' + JOURS[burJour()].toLowerCase()), 'pdf')); msg('Feuille de pose téléchargée ✓');
  } catch (e) { msg('Feuille de pose impossible : ' + e.message, false); }
}
// ----- Comparaison côte à côte (jusqu'à 3 salles) -----
function cmpBascule(id) { X.cmp = (X.cmp || []).filter(x => grpVue().some(g => g.id === x)); if (X.cmp.includes(id)) X.cmp = X.cmp.filter(x => x !== id); else { if (X.cmp.length >= 3) { msg('3 salles au plus dans la comparaison.', false); return; } X.cmp.push(id); }
  garderScroll(); if (X.cmp.includes(id)) setTimeout(() => { const el = $('exCmp'); if (el) el.scrollIntoView({ behavior: 'smooth', block: 'start' }); }, 40); }
function vComparaison() {
  const GG = grpVue(), C = (X.cmp || []).map(id => GG.find(g => g.id === id)).filter(Boolean); X.cmp = C.map(g => g.id);
  if (!C.length) return '';
  const g0 = C[0], autres = GG.filter(g => !C.includes(g) && (g.merged || g.jour === g0.jour) && demiG(g) === demiG(g0)), larg = Math.floor(1180 / C.length) - 24;
  return `<div class="ex-card" id="exCmp" style="border-color:#6d28d9;background:#faf5ff"><div class="flex items-center gap-2 flex-wrap"><h3 style="margin:0;color:#6d28d9">⧉ Comparaison côte à côte (${C.length}/3)</h3><span style="flex:1"></span>
      ${C.length < 3 && autres.length ? `<select style="height:30px;font-size:12px;max-width:300px" onchange="if(this.value)EXSIM.cmpBascule(this.value)"><option value="">+ Ajouter une salle de la même demi-journée…</option>${autres.map(g => `<option value="${esc(g.id)}">Salle ${esc(salle(g.salleId).num)} · ${[...new Set(g.parts.map(p => p.classe))].map(esc).join(' + ')}</option>`).join('')}</select>` : ''}
      <button class="ex-b sm" onclick="EXSIM.cmpVider()">Fermer la comparaison</button></div>
    ${X.ecriture ? '<p class="text-xs text-gray-500 mt-1">✋ Glissez un étudiant d’une salle à l’autre : place vide = déplacement, place occupée = échange.</p>' : ''}
    <div style="display:flex;gap:12px;align-items:flex-start;overflow-x:auto">${C.map(g => { const k = kDe(g), G = sieges(g.salleId), a = alertesPlan(g);
      return `<div style="flex:0 0 auto;max-width:${larg + 20}px"><div class="flex items-center gap-1"><b style="color:#1A4E8A;font-size:13px">Salle ${esc(salle(g.salleId).num)}</b><span class="text-xs text-gray-500">${g.merged ? libDemi(g.demi) : m2h(g.a0) + '–' + m2h(g.a1)} · ${g.pic}/${capSalle(g.salleId)}</span><span style="flex:1"></span><button class="ex-b sm" style="padding:0 6px" title="Retirer de la comparaison" onclick="EXSIM.cmpBascule('${esc(g.id)}')">✕</button></div>
        <div class="text-xs mt-1">${legendeGroupe(g)}</div>${a.txt.length ? `<div class="text-xs" style="color:#b91c1c;margin-top:3px">⚠ ${a.txt.length} alerte(s)</div>` : ''}
        ${planHtml(g, Math.min(1, larg / G.W), k)}</div>`; }).join('')}</div></div>`;
}
function cmpVider() { X.cmp = []; garderScroll(); }

// ----- Surveillants d'une salle (proposition / optimisation) : choix direct, plusieurs avec créneaux -----
// surveillants prévus dans les emplois du temps (proposés en premier, ★)
const edtSurv = () => new Set([].concat(...S().epreuves.map(e => [].concat(...e.salles.map(sa => sa.surv || [])))));
function zoneG(g) { let a0 = g.a0, a1 = g.a1; (g.places || []).filter(estTT).forEach(p => { const P = g.parts.find(q => q.epId === p.epId) || g, h = heuresTT(P.a0, P.a1); a0 = Math.min(a0, h[0]); a1 = Math.max(a1, h[1]); }); return [a0, a1]; }
function fenG(g, sid) { const c = g.cren && g.cren[sid], z = zoneG(g); return c ? [h2m(c[0]), h2m(c[1])] : z; }
function trousG(g) { const z = zoneG(g), W = (g.surv || []).map(x => fenG(g, x)).sort((a, b) => a[0] - b[0]), out = []; let t = z[0];
  W.forEach(w => { if (w[0] > t) out.push([t, Math.min(w[0], z[1])]); t = Math.max(t, w[1]); }); if (t < z[1]) out.push([t, z[1]]); return out.filter(x => x[1] > x[0]); }
function occupeAilleurs(sid, g, w) {
  const R = S().optim || X.prop, o = grpSrc().find(h => h !== g && h.jour === g.jour && (h.surv || []).includes(sid) && ov(...fenG(h, sid), w[0], w[1]));
  if (o) return 'surveille la salle ' + salle(o.salleId).num + ' (' + m2h(o.a0) + '–' + m2h(o.a1) + ')';
  const e = S().epreuves.find(e => (vueEDT() ? (estOral(e) || !e.salles.length) : (!R || !R.epIds.includes(e.id))) && e.jour === g.jour && e.salles.some(sa => sa.surv.includes(sid) && ov(...fenR(Object.assign({ a0: h2m(e.debut), a1: h2m(e.fin) }, sa), sid), w[0], w[1])));
  return e ? 'surveille ' + e.classe + ' · ' + (e.matiere || 'épreuve') + (estOral(e) ? ' (oral)' : '') : '';
}
function vSurvG(g, k) {
  const z = zoneG(g), hs = []; for (let m = z[0]; m < z[1]; m += 15) hs.push(m2h(m)); hs.push(m2h(z[1]));
  const sel = (sid, i, v) => `<select style="height:26px;font-size:11.5px;width:auto;padding:0 4px" onchange="EXSIM.gSurvCren(${k},'${esc(sid)}',${i},this.value)">${(hs.includes(v) ? hs : hs.concat(v).sort()).map(h => `<option ${h === v ? 'selected' : ''}>${h}</option>`).join('')}</select>`;
  const T = trousG(g);
  const chips = (g.surv || []).map(sid => { const w = fenG(g, sid), v = surv(sid), occ = occupeAilleurs(sid, g, w), dis = v && !dispoOk(v, g.jour, w[0], w[1]);
    return `<span class="ex-chip" style="gap:4px;${occ || dis ? 'border-color:#dc2626;background:#fef2f2' : ''}">👁 <b>${esc((v || { nom: '?' }).nom)}</b> ${sel(sid, 0, m2h(w[0]))}–${sel(sid, 1, m2h(w[1]))}${occ ? ` <span style="color:#b91c1c" title="${esc(occ)}">⛔ ${esc(occ)}</span>` : ''}${dis ? ' <span style="color:#b91c1c">⛔ indisponible</span>' : ''}
      ${X.ecriture ? (LR => LR.length ? `<select style="height:24px;font-size:11px;width:auto;max-width:150px;padding:0 4px" title="Remplacer par un surveillant libre sur ce créneau" onchange="if(this.value)EXSIM.gSurvRemp(${k},'${esc(sid)}',this.value)"><option value="">🔁 Remplacer…</option>${LR.map(x => `<option value="${esc(x.id)}">${edtSurv().has(x.id) ? '★ ' : ''}${esc(x.nom)}</option>`).join('')}</select>` : '')(S().surveillants.filter(x => x.id !== sid && !(g.surv || []).includes(x.id) && dispoOk(x, g.jour, w[0], w[1]) && !occupeAilleurs(x.id, g, w)).sort((a, b) => a.nom.localeCompare(b.nom, 'fr'))) : ''}
      <button onclick="EXSIM.gSurvDel(${k},'${esc(sid)}')" title="Retirer">×</button></span>`; }).join(' ');
  const L = S().surveillants.filter(v => !(g.surv || []).includes(v.id)).map(v => { const w = T[0] || z, occ = occupeAilleurs(v.id, g, w), ok = dispoOk(v, g.jour, w[0], w[1]);
    return { v, rang: !occ && ok ? 0 : occ ? 1 : 2, lib: !occ && ok ? 'libre' : occ ? occ : 'indisponible' }; }).sort((a, b) => a.rang - b.rang || a.v.nom.localeCompare(b.v.nom, 'fr'));
  return `<div style="margin-top:8px;display:flex;flex-wrap:wrap;gap:6px;align-items:center"><span class="text-xs font-black uppercase" style="color:#1A4E8A">👁 Surveillance ${m2h(z[0])}–${m2h(z[1])}</span>${chips || '<span class="text-xs" style="color:#b91c1c;font-weight:700">aucun surveillant</span>'}
    ${(() => { const LL = L.filter(x => x.rang === 0).sort((a, b) => (edtSurv().has(b.v.id) ? 1 : 0) - (edtSurv().has(a.v.id) ? 1 : 0) || a.v.nom.localeCompare(b.v.nom, 'fr')), w = T[0] || z;
      if (!T.length && g.surv.length) return '';
      if (!LL.length) return `<span class="text-xs" style="color:#b91c1c;font-weight:700">Aucun surveillant libre ${m2h(w[0])}–${m2h(w[1])}</span>`;
      return `<span class="text-xs text-gray-500">Libres ${m2h(w[0])}–${m2h(w[1])} :</span>` + LL.slice(0, 6).map(x => `<button class="ex-b sm" style="padding:0 8px" title="${edtSurv().has(x.v.id) ? 'Prévu dans les emplois du temps' : 'Libre sur ce créneau'}" onclick="EXSIM.gSurvAdd(${k},'${esc(x.v.id)}')">${edtSurv().has(x.v.id) ? '★ ' : ''}${esc(x.v.nom)} +</button>`).join('')
        + (LL.length > 6 ? `<select style="height:28px;font-size:12px;width:auto;max-width:220px" onchange="if(this.value)EXSIM.gSurvAdd(${k},this.value)"><option value="">+ ${LL.length - 6} autre(s) libre(s)…</option>${LL.slice(6).map(x => `<option value="${esc(x.v.id)}">${esc(x.v.nom)}</option>`).join('')}</select>` : ''); })()}
    ${T.length ? `<span class="text-xs" style="color:#b45309;font-weight:700">⚠ Non surveillée : ${T.map(t => m2h(t[0]) + '–' + m2h(t[1])).join(', ')}</span>` : '<span class="text-xs" style="color:#047857;font-weight:700">✓ Surveillance couverte</span>'}</div>`;
}
const aPourvoir0 = R => R.groupes.filter(g => !(g.surv || []).length || trousG(g).length).length;
function majSurvG(g) {
  const R = S().optim || X.prop; g.cren = g.cren || {}; Object.keys(g.cren).forEach(x => { if (!g.surv.includes(x)) delete g.cren[x]; });
  g.manque = trousG(g).length ? 1 : 0;
  if (R) { R.apres.hSurv = R.groupes.reduce((t, h) => t + (h.surv || []).reduce((u, x) => u + ((w => w[1] - w[0])(fenG(h, x))), 0), 0);
    const gardes = new Set([].concat(...R.groupes.map(h => h.surv || []))), init = new Set([].concat(...S().epreuves.filter(e => R.epIds.includes(e.id)).map(e => [].concat(...e.salles.map(sa => sa.surv)))));
    R.liberes = [...init].filter(x => !gardes.has(x)); }
  propTouchee();
  garderScroll();
}
function gSurvAdd(k, sid) { const g = grpSrc()[k]; if (!g) return;
  if (vueEDT()) { const T = trousG(g), rel = (g.surv || []).length && T.length; edtSurvMaj(g, sa => { if (!sa.surv.includes(sid)) sa.surv.push(sid); if (rel) sa.cren[sid] = [m2h(T[0][0]), m2h(T[0][1])]; }, `${(surv(sid) || { nom: '?' }).nom} affecté(e) à la salle ${salle(g.salleId).num}`); return; } g.surv = g.surv || []; const T = trousG(g); g.surv.push(sid); g.cren = g.cren || {};
  if (g.surv.length > 1 && T.length) g.cren[sid] = [m2h(T[0][0]), m2h(T[0][1])];
  msg(`${(surv(sid) || { nom: '?' }).nom} affecté(e) à la salle ${salle(g.salleId).num}`); majSurvG(g); }
function gSurvTous(mi, sid) {   // même surveillant sur tous les jours d'une salle (vue fusionnée), là où il n'y est pas déjà
  const m = (X.mergeG || [])[mi], R = S().optim || X.prop; if (!m || !R) return;
  m.src.map(i => R.groupes[i]).filter(Boolean).forEach(g => { if (!(g.surv || []).includes(sid)) { const T = trousG(g); g.surv = (g.surv || []).concat(sid); g.cren = g.cren || {}; if (g.surv.length > 1 && T.length) g.cren[sid] = [m2h(T[0][0]), m2h(T[0][1])]; g.manque = trousG(g).length ? 1 : 0; } });
  msg(`${(surv(sid) || { nom: '?' }).nom} affecté(e) à la salle ${salle(m.salleId).num} tous les jours (${m.demi === 'matin' ? 'matin' : 'après-midi'})`);
  majSurvG(R.groupes[m.src[0]]);
}
function gSurvRemp(k, old, sid) {   // changer de surveillant en gardant ses horaires
  const g = grpSrc()[k]; if (!g) return; const txt = `${(surv(old) || { nom: '?' }).nom} → ${(surv(sid) || { nom: '?' }).nom} (salle ${salle(g.salleId).num})`;
  if (vueEDT()) { edtSurvMaj(g, sa => { sa.surv = sa.surv.map(x => x === old ? sid : x); if (sa.cren[old]) { sa.cren[sid] = sa.cren[old]; delete sa.cren[old]; } }, txt); return; }
  g.surv = (g.surv || []).map(x => x === old ? sid : x); if (g.cren && g.cren[old]) { g.cren[sid] = g.cren[old]; delete g.cren[old]; } msg(txt); majSurvG(g);
}
function gSurvDel(k, sid) { const g = grpSrc()[k]; if (!g) return;
  if (vueEDT()) { edtSurvMaj(g, sa => { sa.surv = sa.surv.filter(x => x !== sid); delete sa.cren[sid]; }, `${(surv(sid) || { nom: '?' }).nom} retiré(e) de la salle ${salle(g.salleId).num}`); return; } g.surv = (g.surv || []).filter(x => x !== sid); majSurvG(g); }
function gSurvCren(k, sid, i, v) { const g = grpSrc()[k]; if (!g) return; const z = zoneG(g), c = (g.cren && g.cren[sid] ? g.cren[sid] : [m2h(z[0]), m2h(z[1])]).slice(); c[i] = v;
  if (h2m(c[0]) >= h2m(c[1])) { msg('Créneau invalide : l’heure de fin doit suivre l’heure de début.', false); garderScroll(); return; }
  if (vueEDT()) { edtSurvMaj(g, sa => { if (h2m(c[0]) === z[0] && h2m(c[1]) === z[1]) delete sa.cren[sid]; else sa.cren[sid] = c.slice(); }, ''); return; }
  g.cren = g.cren || {}; if (h2m(c[0]) === z[0] && h2m(c[1]) === z[1]) delete g.cren[sid]; else g.cren[sid] = c; majSurvG(g); }
function plansTous(R) {
  const appl = !!S().optim, edt = vueEDT();
  let html = (edt ? vBurRappel() : '') + vNonRep(vueEDT() ? null : R, R.groupes) + vComparaison() + `<div class="flex items-center gap-2 flex-wrap mb-2"><p class="text-xs text-gray-500" style="flex:1">${edt ? 'Plans selon l’emploi du temps' : appl ? 'Plans de l’optimisation appliquée' : '<b>Proposition non appliquée</b> — plans indicatifs, recalculés si vous changez une salle ou figez une classe'} : chaque bureau affiche le nom et la classe de chaque étudiant${R.params && R.params.binome ? ' (bureaux de 2 : une épreuve à gauche, l’autre à droite)' : ''}.</p>
    <button class="ex-b sm ora" onclick="EXSIM.pdfPlans()">⬇ Tous les plans (PDF)</button><button class="ex-b sm ora" onclick="EXSIM.pdfEmargEpreuves()" title="Une feuille par jour, par salle et par épreuve">✍ Toutes les feuilles d'émargement (PDF)</button></div>`, jour = -1;
  let dm = '';
  const btnM = (j, d) => X.ecriture && !edt && R.groupes.some(h => h.jour !== j && demiG(h) === d) ? `<button class="ex-b sm vio" style="margin-left:8px;text-transform:none;letter-spacing:0" title="Chaque étudiant reprend la même salle et la même place les autres ${d === 'matin' ? 'matins' : 'après-midi'} où il a un écrit" onclick="EXSIM.appliquerModele(${j},'${d}')">📋 Plan type : appliquer à tous les ${d === 'matin' ? 'matins' : 'après-midi'}</button>` : '';
  const DV = X.demiVue = X.demiVue || 'matin', FG = fusionVue() ? fusion(R) : R.groupes.map(g => Object.assign({ demi: demiG(g) }, g)), nM = FG.filter(g => g.demi === 'matin').length, nA = FG.length - nM, uS = fusionVue() ? 'salle(s)' : 'salle·jour';
  html += `<div class="flex gap-2 items-center flex-wrap" style="margin:6px 0 10px;padding:8px;background:#f1f5f9;border-radius:10px">
    <button class="ex-b ${DV === 'matin' ? 'vio' : ''}" onclick="EXSIM.demiVue('matin')">🌅 Plans du matin <span class="text-xs">(${nM} ${uS})</span></button>
    <button class="ex-b ${DV === 'aprem' ? 'vio' : ''}" onclick="EXSIM.demiVue('aprem')">🌇 Plans de l'après-midi <span class="text-xs">(${nA} ${uS})</span></button>
    <span class="text-xs text-gray-500">${vueEDT() ? 'Un plan par salle et par demi-journée, selon l’emploi du temps.' : X.vueEmarg ? 'Feuilles d’émargement par salle et par jour.' : 'Un seul plan par salle pour la demi-journée, identique toute la semaine : seuls les épreuves et les surveillants changent selon les jours.'}</span>
    ${X.vueEmarg ? `<button class="ex-b sm vio" style="margin-left:auto" onclick="EXSIM.vueEmarg(false)">🪑 Revenir aux plans</button>` : `<button class="ex-b sm" style="margin-left:auto" onclick="EXSIM.vueEmarg(true)">✍ Voir les feuilles d'émargement par salle</button>`}</div>`;
  if (fusionVue()) {   // une simulation des salles pour le matin, une pour l'après-midi : mêmes salles et mêmes places tous les jours
    const MG = grpVue().filter(m => m.demi === DV);
    html += `<h3 style="margin:14px 0 6px;color:#6d28d9">${DV === 'matin' ? '🌅 Salles du matin' : "🌇 Salles de l'après-midi"} — ${MG.length} salle(s), même plan toute la semaine</h3>`;
    MG.forEach(m => { html += vPlan(m, kDe(m)); });
  } else
  R.groupes.map((g, k) => ({ g, k })).filter(x => demiG(x.g) === DV).sort((a, b) => a.g.jour - b.g.jour || salle(a.g.salleId).num.localeCompare(salle(b.g.salleId).num, 'fr', { numeric: true })).forEach(({ g, k }) => {
    if (g.jour !== jour) { jour = g.jour; html += `<h3 style="margin:18px 0 6px;color:#6d28d9;display:flex;align-items:center;flex-wrap:wrap">📅 ${esc(libJour(jour))} — ${DV === 'matin' ? 'matin' : 'après-midi'}</h3>`; }
    html += X.vueEmarg ? vEmargSalle(g, k) : vPlan(g, k); });
  if (!R.groupes.some(g => demiG(g) === DV)) html += `<p class="text-sm text-gray-500">Aucun écrit ${DV === 'matin' ? 'le matin' : "l'après-midi"}.</p>`;
  return html || '<p class="text-sm text-gray-500">Aucune salle dans cette proposition.</p>';
}
function vEmargSalle(g, k) {
  const L = placesTriees(g), nT = L.filter(estTT).length;
  return `<div class="ex-card" style="max-width:1000px"><div class="flex items-center gap-2 flex-wrap"><img src="logo-hecg.png" alt="HECG" style="height:34px"><div style="flex:1"><b style="color:#1A4E8A;font-size:15px">Feuille d'émargement — Salle ${esc(salle(g.salleId).num)}</b>
      <div class="text-xs text-gray-500">${esc(libJour(g.jour))} ${demiG(g) === 'matin' ? 'matin' : 'après-midi'} · ${m2h(g.a0)}–${m2h(g.a1)} · Surveillant(s) : <b>${esc(nomsSurv(g.surv || [], g))}</b>${nT ? ` · ${nT} TT` : ''}</div></div>
      <button class="ex-b sm ora" onclick="EXSIM.pdfEmargement(${k})">⬇ PDF de cette salle</button></div>
    <div class="mt-2">${legendeGroupe(g)}</div>
    <table class="ex-tbl mt-2"><thead><tr><th style="width:44px">Place</th><th>Candidat</th><th>Classe</th><th>Épreuves · horaires</th><th style="width:180px">Émargement</th></tr></thead><tbody>
    ${L.map(p => `<tr ${estTT(p) ? 'style="background:#fef9c3"' : ''}><td style="text-align:center"><b>${p.s + 1}</b></td><td><b ${X.ecriture ? `style="cursor:pointer" title="Cliquer : absent / tiers temps" onclick="EXSIM.etuMenu(event,'${esc(p.id || '')}','${esc(p.classe)}','${esc(p.nom).replace(/&#39;/g, '')}')"` : ''}>${esc(nomTri(p.nom))}</b>${estTT(p) ? ' <b class="ex-tt">TT</b>' : ''}</td><td><span class="ex-dot" style="display:inline-block;background:${couleur(p.classe)}"></span> ${esc(p.classe)}</td>
      <td class="text-xs">${(g.places || []).filter(q => cleE(q, q) === cleE(p, p)).map(q => { const P = g.parts.find(x => x.epId === q.epId) || g; return esc((P.matiere || 'Épreuve') + ' ' + horaires(q, P.a0, P.a1)); }).join('<br>')}</td><td style="height:34px"></td></tr>`).join('')}</tbody></table></div>`;
}
function vPlan(g, k) {
  const L = placesTriees(g); if (k == null) k = kDe(g);
  const titre = g.merged ? `🪑 Salle ${esc(salle(g.salleId).num)} · ${libDemi(g.demi)} · ${nbEtus(g)} / ${capSalle(g.salleId)} places` : `🪑 Salle ${esc(salle(g.salleId).num)} · ${esc(libJour(g.jour))} ${demiG(g) === 'matin' ? 'matin' : 'après-midi'} · ${m2h(g.a0)}–${m2h(g.a1)} · ${nbEtus(g)} / ${capSalle(g.salleId)} places`;
  const R = S().optim || X.prop, SG = g.merged ? g.src.map(i => R.groupes[i]).filter(Boolean) : [], manqueS = SG.filter(h => !(h.surv || []).length || trousG(h).length).length;
  const tousL = g.merged ? S().surveillants.filter(v => SG.some(h => !(h.surv || []).includes(v.id)) && SG.every(h => (h.surv || []).includes(v.id) || (dispoOk(v, h.jour, ...zoneG(h)) && !occupeAilleurs(v.id, h, zoneG(h))))) : [];
  const survJ = g.merged && X.ecriture ? `<details class="mt-1" ${manqueS ? 'open' : ''}><summary class="text-xs font-bold cursor-pointer" style="color:${manqueS ? '#b45309' : '#1A4E8A'}">👁 Surveillants (${g.surv.map(x => esc((surv(x) || { nom: '?' }).nom)).join(', ') || 'aucun'})${manqueS ? ` — ⚠ ${manqueS} jour(s) à pourvoir` : ' — ✓ complet'}</summary>
    ${tousL.length ? `<div style="margin:6px 0 4px 10px" class="text-xs"><b>Libres tous les jours de cette salle :</b> ${tousL.map(v => `<button class="ex-b sm" style="padding:0 8px" onclick="EXSIM.gSurvTous(${X.mergeG.indexOf(g)},'${esc(v.id)}')">${edtSurv().has(v.id) ? '★ ' : ''}${esc(v.nom)} → tous les jours</button>`).join(' ')}</div>` : ''}${g.src.map(i => R.groupes[i]).filter(Boolean).map(h => `<div style="margin-left:10px"><span class="text-xs text-gray-500">${esc(libJour(h.jour))} · ${h.parts.map(p => esc(p.classe + ' ' + (p.matiere || ''))).join(', ')}</span>${vSurvG(h, R.groupes.indexOf(h))}</div>`).join('')}</details>` : '';
  return `<div class="ex-card" id="exPlan_${g.merged ? kId(g) : k}"><div class="flex items-center gap-2 flex-wrap"><h3 style="margin:0;color:#1A4E8A;font-size:14px;text-transform:none;letter-spacing:0">${titre}</h3><span style="flex:1"></span>
    ${X.ecriture && rangsSalle(g.salleId) ? `<button class="ex-b sm" title="Retirer le dernier bureau de la salle" onclick="EXSIM.dDeskDel('${esc(g.salleId)}')">➖ Bureau</button><button class="ex-b sm" title="Ajouter un bureau de 2 places" onclick="EXSIM.dDeskAdd('${esc(g.salleId)}')">➕ Bureau</button>` : ''}${dispoBtn(g.salleId)}${X.ecriture && vueEDT() ? `<button class="ex-b sm" title="Annuler les ajouts, échanges et déplacements faits à la main dans cette salle" onclick="EXSIM.edtReinitSalle(${k})">↺ Remettre à zéro la salle</button>` : ''}<button class="ex-b sm ${(X.cmp || []).includes(g.id) ? 'vio' : ''}" title="Afficher cette salle côte à côte avec d'autres (3 max)" onclick="EXSIM.cmpBascule('${esc(g.id)}')">⧉ Comparer</button><button class="ex-b sm ora" onclick="EXSIM.pdfPlans(${k})">⬇ PDF de ce plan</button></div>
    ${X.dispoOuv === g.salleId ? vDispo(g.salleId) : ''}
    <div class="mt-2">${legendeGroupe(g)}</div><p class="text-xs text-gray-400 mt-1">📐 ${esc(resumeDispo(g.salleId))}</p>
    ${g.merged ? survJ : X.ecriture ? vSurvG(g, k) : `<p class="text-xs mt-1"><b style="color:#1A4E8A">👁 Surveillance :</b> ${esc(nomsSurv(g.surv || [], g))}</p>`}
    ${(a => a.txt.length ? `<div class="ex-warn">⚠ ${a.txt.map(esc).join('<br>⚠ ')}</div>` : '')(alertesPlan(g))}
    ${X.ecriture ? `<p class="text-xs text-gray-500 mt-1">✋ Glissez un étudiant vers une autre place ou une autre salle de la même demi-journée : place vide = déplacement, place occupée = échange.${vueEDT() ? ' Cliquez sur une place : <b>place libre</b> = ajouter un étudiant (les non placés d’abord) · <b>place occupée</b> = échanger, déplacer, noter absent.' : ' Le changement vaut pour toute la semaine.'}</p>` : ''}
    <div style="overflow:auto">${planHtml(g, null, k)}</div>
    <details><summary class="text-sm font-bold cursor-pointer">Liste alphabétique (${L.length})${L.some(estTT) ? ` · <span style="background:#fde047;border-radius:4px;padding:0 5px">${L.filter(estTT).length} TT</span>` : ''}</summary><table class="ex-tbl mt-2"><thead><tr><th>Étudiant</th><th>Classe</th><th>Place</th><th>Horaires</th><th>TT</th><th></th></tr></thead><tbody>${L.map(p => { return `<tr ${estTT(p) ? 'style="background:#fef9c3"' : ''}><td>${esc(nomTri(p.nom))}</td><td>${esc(p.classe)}</td><td><b>${p.s + 1}</b></td><td>${esc(creneauxEtu(g, p))}</td>
      <td><input type="checkbox" style="width:auto" ${X.ecriture ? '' : 'disabled'} ${estTT(p) ? 'checked' : ''} onchange="EXSIM.ttBascule('${esc(p.id || '')}','${esc(p.classe)}','${esc(p.nom).replace(/&#39;/g, '')}')"></td>
      <td>${X.ecriture ? `<button class="ex-b sm" style="padding:0 6px;color:#b91c1c" title="Cet étudiant ne viendra pas : le retirer partout" onclick="if(confirm('Retirer ${esc(nomTri(p.nom)).replace(/&#39;/g, '')} ? Il ne figurera plus sur les plans ni les émargements.'))EXSIM.absBascule('${esc(p.id || '')}','${esc(p.classe)}','${esc(p.nom).replace(/&#39;/g, '')}')">🚫</button>` : ''}</td></tr>`; }).join('')}</tbody></table></details></div>`;
}
// ----- Disposition des bureaux, salle par salle (2 rangées de 2, 2 rangées de 3, ou mixte rangée par rangée) -----
function resumeDispo(id) {
  const R = rangsSalle(id), t = typeDispo(id);
  if (!R) return 'Plan de salle enregistré · ' + capSalle(id) + ' places';
  const lib = { '2x2': '2 rangées de bureaux de 2', '2x3': '2 rangées de bureaux de 3', mixte: 'Mixte' }[t] || 'Mixte';
  return `${lib} · ${R.length} rangée(s) · ${R.reduce((t, r) => t + r.length, 0)} bureaux · ${capSalle(id)} places`;
}
function dispoBtn(id) { return X.ecriture ? `<button class="ex-b sm ${X.dispoOuv === id ? 'vio' : ''}" title="Ajuster la disposition des bureaux de cette salle" onclick="event.preventDefault();event.stopPropagation();EXSIM.dispoOuv('${esc(id)}')">📐 Disposition</button>` : ''; }
function vDispo(id) {
  const sa = (S().salles || []).find(x => x.id === id); if (!sa) return '';
  const R = rangsSalle(id), t = typeDispo(id), cap = salle(id).capacite || 0, n = capSalle(id), e = esc(id);
  const b = (k, l) => `<button class="ex-b sm ${t === k ? 'vio' : ''}" onclick="EXSIM.dType('${e}','${k}')">${l}</button>`;
  const lignes = R ? R.map((r, i) => `<span style="display:inline-flex;align-items:center;gap:4px;background:#fff;border:1px solid #e2e8f0;border-radius:8px;padding:3px 6px;font-size:12px">
      <b style="color:#64748b">R${i + 1}</b><input list="exDispoL" value="${r.join('+')}" style="width:74px;height:26px;font-size:12px;text-align:center" title="Bureaux de gauche à droite, ex. 2+2, 3+3, 2+3, 2+2+2" onchange="EXSIM.dRang('${e}',${i},this.value)">
      <button class="ex-b sm" style="padding:0 6px" title="Retirer le dernier bureau de cette rangée" onclick="EXSIM.dDeskDel('${e}',${i})">−</button><button class="ex-b sm" style="padding:0 6px" title="Ajouter un bureau à cette rangée" onclick="EXSIM.dDeskAdd('${e}',${i})">+</button>
      <button class="ex-b sm" style="padding:0 6px" title="Supprimer cette rangée" onclick="EXSIM.dRangDel('${e}',${i})">✕</button></span>`).join(' ') : '';
  return `<div style="margin-top:8px;padding:10px 12px;border:1.5px solid #a78bfa;border-radius:10px;background:#faf5ff">
    <div class="flex items-center gap-2 flex-wrap"><b style="font-size:13px">📐 Disposition — Salle ${esc(salle(id).num)}</b>
      <span class="text-xs text-gray-500">${n} places${cap && cap !== n ? ` <b style="color:#b45309">(fiche salle : ${cap})</b>` : ''}</span><span style="flex:1"></span>
      ${b('2x2', '🪑🪑 🪑🪑 2 rangées de 2')}${b('2x3', '🪑🪑🪑 🪑🪑🪑 2 rangées de 3')}${b('mixte', '✏ Mixte — rangée par rangée')}${plan(id) ? b('plan', '🗺 Plan enregistré') : ''}</div>
    ${R ? `<p class="text-xs text-gray-500" style="margin:6px 0">Chaque rangée (de l'avant vers le fond) = tailles des bureaux de gauche à droite, séparés par une allée. Modifier une rangée passe la salle en « mixte ». − / + : retirer ou ajouter un bureau dans la rangée ; sur le plan, ✕ retire un bureau précis.</p>
      <div style="display:flex;flex-wrap:wrap;gap:6px;align-items:center">${lignes}
      <button class="ex-b sm" onclick="EXSIM.dRangAdd('${e}')">+ Rangée</button></div>
      <datalist id="exDispoL">${['2+2', '3+3', '2+3', '3+2', '2+2+2', '3+3+3', '2', '3', '2+2+2+2'].map(v => `<option value="${v}">`).join('')}</datalist>` : '<p class="text-xs text-gray-500" style="margin:6px 0">Le plan de salle dessiné dans l’onglet Salles est utilisé tel quel.</p>'}
    ${R ? `<div class="flex items-center gap-1 flex-wrap" style="margin-top:8px"><span class="text-xs font-bold" style="color:#1A4E8A;margin-right:4px">🧑‍🏫 Bureau du prof :</span>${Object.keys(PROF_POS).map(k => `<button class="ex-b sm ${profPos(id) === k ? 'vio' : ''}" onclick="EXSIM.profPlace('${e}','${k}')">${{ ag: '↖', ac: '⬆', ad: '↗', fg: '↙', fc: '⬇', fd: '↘' }[k]} ${PROF_POS[k]}</button>`).join('')}<span class="text-xs text-gray-400" style="margin-left:4px">— ou glissez-le directement sur le plan</span></div>` : '<p class="text-xs text-gray-400" style="margin:6px 0 0">Bureau du prof : position du plan enregistré.</p>'}
    <p class="text-xs text-gray-400" style="margin:6px 0 0">Bureaux de 3 : les deux épreuves alternent (A B A), jamais deux voisins directs de la même épreuve. Les plans de cette salle sont recalculés aussitôt${S().optim ? ' et enregistrés' : ''}.</p></div>`;
}
function profDrag(ev, id) { ev.stopPropagation(); ev.dataTransfer.setData('text/plain', 'prof|' + id); ev.dataTransfer.effectAllowed = 'move'; }
function profDrop(ev, id) {
  const d = String(ev.dataTransfer.getData('text/plain')); if (!d.startsWith('prof|')) return; ev.preventDefault();
  if (d.slice(5) !== id) { msg('Le bureau du professeur se déplace dans sa propre salle.', false); return; }
  const r = ev.currentTarget.getBoundingClientRect(), fx = (ev.clientX - r.left) / r.width, fy = (ev.clientY - r.top) / r.height;
  profPlace(id, (fy < 0.5 ? 'a' : 'f') + (fx < 0.34 ? 'g' : fx > 0.66 ? 'd' : 'c'));
}
function profPlace(id, pos) {
  if (!X.ecriture || !PROF_POS[pos]) return;
  const sa = (S().salles || []).find(x => x.id === id); if (!sa) return;
  sa.prof = pos; modifie();
  if (S().optim || S().statut === 'terminee') { clearTimeout(X._svPlan); X._svPlan = setTimeout(() => enregistrer(), 1500); }
  msg(`Salle ${salle(id).num} : bureau du professeur ${PROF_POS[pos].toLowerCase()}`); garderScroll();
}
function dispoOuv(id) { X.dispoOuv = X.dispoOuv === id ? null : id; garderScroll(); }
function garderScroll() { const b = $('exBody'), y = b ? b.scrollTop : 0; rendreCorps(); if (b) b.scrollTop = y; }
function majDispo(id, d) {
  if (!X.ecriture) return;
  const sa = (S().salles || []).find(x => x.id === id); if (!sa) return;
  sa.dispo = d;
  [S().optim, X.prop, X.propAlt].forEach(R => { if (R) replacerSemaine(R, id); });
  modifie();
  if (S().optim || S().statut === 'terminee') { clearTimeout(X._svPlan); X._svPlan = setTimeout(() => enregistrer(), 1500); }
  msg(`Salle ${salle(id).num} : ${resumeDispo(id)}`);
  garderScroll();
}
function dType(id, t) {
  const cap = salle(id).capacite || capSalle(id), R = rangsSalle(id);
  if (t === 'plan') return majDispo(id, { mode: 'plan' });
  if (t === 'mixte') return majDispo(id, { type: 'mixte', rangs: (R || rangsPreset(DISPO_MOTIFS['2x2'], cap)).map(r => r.slice()) });
  majDispo(id, { type: t, rangs: rangsPreset(DISPO_MOTIFS[t], cap) });
}
function dRang(id, i, v) {
  const r = String(v || '').split(/[^0-9]+/).filter(Boolean).map(Number);
  if (!r.length || r.some(x => x < 1 || x > 6)) { msg('Rangée invalide : indiquez les bureaux de gauche à droite, ex. 2+2 ou 3+3 (1 à 6 places par bureau).', false); garderScroll(); return; }
  const R = (rangsSalle(id) || []).map(x => x.slice()); R[i] = r; majDispo(id, { type: 'mixte', rangs: R });
}
function rangsEdit(id) { const R = rangsSalle(id); if (!R) { msg('Salle sur plan enregistré : choisissez d’abord 2 rangées de 2, de 3 ou mixte.', false); return null; } return R.map(x => x.slice()); }
function dDeskAdd(id, ri, n) {   // ajoute un bureau (2 places par défaut) à la rangée ri (défaut : dernière rangée, ou nouvelle rangée si elle est pleine)
  const R = rangsEdit(id); if (!R) return;
  const larg = Math.max(2, ...R.map(r => r.length));
  if (ri == null) { ri = R.length - 1; if (ri < 0 || R[ri].length >= larg) { R.push([]); ri = R.length - 1; } }
  R[ri].push(n || (R[ri][R[ri].length - 1] || 2)); majDispo(id, { type: 'mixte', rangs: R });
}
function dDeskDel(id, ri, bi) {  // retire le bureau bi de la rangée ri (défaut : dernier bureau de la salle)
  const R = rangsEdit(id); if (!R) return;
  if (ri == null) { ri = R.length - 1; bi = R[ri].length - 1; }
  if (!R[ri]) return; R[ri].splice(bi == null ? R[ri].length - 1 : bi, 1); if (!R[ri].length) R.splice(ri, 1);
  if (!R.length) { msg('Il faut au moins un bureau.', false); return; }
  majDispo(id, { type: 'mixte', rangs: R });
}
function dRangAdd(id) { const R = (rangsSalle(id) || []).map(x => x.slice()); R.push((R[R.length - 1] || [2, 2]).slice()); majDispo(id, { type: 'mixte', rangs: R }); }
function dRangDel(id, i) { const R = (rangsSalle(id) || []).map(x => x.slice()); if (R.length <= 1) { msg('Il faut au moins une rangée.', false); return; } R.splice(i, 1); majDispo(id, { type: 'mixte', rangs: R }); }
function voirPlan(k) { X.oVue = 'plans'; X.planSel = null; X.vueEmarg = false; const g = k != null && grpSrc()[k]; if (g) X.demiVue = demiG(g); rendreCorps();
  if (g && fusionVue()) { const m = (X.mergeG || []).findIndex(x => x.src.includes(k)); if (m >= 0) k = 'm' + m; }
  if (k != null) setTimeout(() => { const el = $('exPlan_' + k); if (el) el.scrollIntoView({ behavior: 'smooth', block: 'start' }); }, 40); }
/* ---------- exports Excel / PDF aux couleurs HECG (bleu #1A4E8A, orange #F26522) ---------- */
const RGB = h => [parseInt(h.slice(1, 3), 16), parseInt(h.slice(3, 5), 16), parseInt(h.slice(5, 7), 16)];
const PALE = (h, k) => RGB(h).map(v => Math.round(v + (255 - v) * (k == null ? 0.84 : k)));
const charger = src => new Promise((ok, ko) => { const t = document.createElement('script'); t.src = src; t.onload = ok; t.onerror = () => ko(new Error('bibliothèque indisponible')); document.head.appendChild(t); });
let XS = null, LOGO;
async function libExcel() {
  if (XS) return XS;
  const ancien = window.XLSX;                 // la page utilise déjà SheetJS : on le restaure après chargement
  await charger('https://cdn.jsdelivr.net/npm/xlsx-js-style@1.2.0/dist/xlsx.bundle.js');
  XS = window.XLSX; if (ancien) window.XLSX = ancien;
  return XS;
}
async function libPdf() {
  if (!(window.jspdf && window.jspdf.jsPDF)) await charger('https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js');
  if (!window.jspdf.jsPDF.API.autoTable) await charger('https://cdnjs.cloudflare.com/ajax/libs/jspdf-autotable/3.8.2/jspdf.plugin.autotable.min.js');
  return window.jspdf.jsPDF;
}
async function logo() {
  if (LOGO !== undefined) return LOGO;
  try {
    const rp = await fetch(new URL('logo-hecg.png', location.href).href, { cache: 'force-cache' }); if (!rp.ok) throw new Error('logo ' + rp.status);
    const b = await rp.blob();
    const url = await new Promise(ok => { const f = new FileReader(); f.onload = () => ok(f.result); f.readAsDataURL(b); });
    const img = await new Promise((ok, ko) => { const i = new Image(); i.onload = () => ok(i); i.onerror = ko; i.src = url; });
    const c = document.createElement('canvas'), k = 600 / img.width; c.width = 600; c.height = Math.round(img.height * k);
    c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
    LOGO = { url: c.toDataURL('image/png'), r: c.height / c.width };
  } catch (e) { console.warn('Logo HECG indisponible', e); return null; }   // pas de mise en cache de l'échec : nouvel essai au prochain export
  return LOGO;
}
const nomFichier = (t, ext) => ((S().titre || 'Simulation') + ' - ' + t).replace(/[\\/:*?"<>|]+/g, ' ').replace(/\s+/g, ' ').trim() + '.' + ext;
const semaineTxt = () => S().lundi ? `Semaine du ${dateJour(0)} au ${dateJour(S().nbJours - 1)}` : '';
const H1 = m => (m / 60).toFixed(1).replace('.', ',') + ' h';
const nomsSurv = (L, r) => L.map(x => (surv(x) || { nom: '?' }).nom + (r && r.cren && r.cren[x] ? ' (' + libZ([fenR(r, x)]) + ')' : '')).join(', ') || '—';
const LIBV = { salle: 'par salle', classe: 'par classe', surv: 'par surveillant' };

// Données communes aux exports : une « section » = titre, sous-titre, colonnes, lignes
function sections(vue, filtre, version) {
  const s = S(), R = affectations(version);
  if (vue === 'salle') return s.salles.filter(x => !filtre || x.id === filtre).map(x => {
    const L = R.filter(r => r.salleId === x.id), occ = L.reduce((t, r) => t + r.a1 - r.a0, 0), dispo = (h1() - h0()) * s.nbJours;
    return { titre: `Salle ${x.num} — ${x.campus}`, sous: `${capSalle(x.id)} places · occupée ${H1(occ)} sur ${H1(dispo)} (${dispo ? Math.round(occ / dispo * 100) : 0} %)`,
      cols: ['Jour', 'Horaires', 'Classe(s) et épreuve', 'Effectif', 'Surveillant(s)'], larg: [18, 15, 50, 12, 34],
      couleurs: L.map(r => couleur(r.parts[0].classe)), vide: 'Salle libre toute la semaine.',
      rows: L.map(r => [libJour(r.jour), m2h(r.a0) + ' – ' + m2h(r.a1), r.parts.map(p => p.classe + ' · ' + (p.matiere || 'Épreuve') + (r.parts.length > 1 ? ' (' + m2h(p.a0) + '–' + m2h(p.a1) + ')' : '')).join('\n'),
        r.parts.reduce((t, p) => t + p.n, 0) + ' / ' + capSalle(x.id), nomsSurv(r.surv, r)]) };
  });
  if (vue === 'classe') return s.classes.filter(c => !filtre || c.classe === filtre).map(c => {
    const E = s.epreuves.filter(e => e.classe === c.classe), tot = E.reduce((t, e) => t + h2m(e.fin) - h2m(e.debut), 0);
    return { titre: c.classe, coul: couleur(c.classe), sous: `${effectif(c.classe)} étudiant(s) · ${E.length} épreuve(s) · ${H1(tot)} d'épreuves`,
      cols: ['Jour', 'Horaires', 'Épreuve', 'Salle(s)', 'Surveillant(s)'], larg: [18, 15, 38, 34, 34], couleurs: E.map(() => couleur(c.classe)), vide: 'Aucune épreuve.',
      rows: E.map(e => { const L = R.filter(r => r.parts.some(p => p.epId === e.id));
        return [libJour(e.jour), e.debut + ' – ' + e.fin, (e.matiere || 'Épreuve') + (e.note ? '\n' + e.note : ''),
          L.map(r => 'Salle ' + salle(r.salleId).num + ' · ' + r.parts.filter(p => p.epId === e.id).reduce((t, p) => t + p.n, 0) + ' étu.' + (r.parts.length > 1 ? ' (avec ' + r.parts.filter(p => p.epId !== e.id).map(p => p.classe).join(', ') + ')' : '')).join('\n') || '—',
          L.map(r => nomsSurv(r.surv, r)).join('\n')]; }) };
  });
  return s.surveillants.filter(v => !filtre || v.id === filtre).map(v => {
    const L = R.filter(r => r.surv.includes(v.id)).map(r => { const w = fenR(r, v.id); return Object.assign({}, r, { a0: w[0], a1: w[1], cren: null, crenAutres: r }); }), tot = L.reduce((t, r) => t + r.a1 - r.a0, 0);
    return { titre: v.nom, sous: `${H1(tot)} de surveillance · disponibilités : ${Array.from({ length: s.nbJours }, (_, j) => JOURS[j].slice(0, 3) + '. ' + dispoTexte(v, j)).join(' · ')}`,
      cols: ['Jour', 'Horaires', 'Salle', 'Classe(s) et épreuve', 'Avec'], larg: [18, 15, 14, 50, 34], couleurs: L.map(r => couleur(r.parts[0].classe)), vide: 'Aucune surveillance.',
      rows: L.map(r => [libJour(r.jour), m2h(r.a0) + ' – ' + m2h(r.a1), 'Salle ' + salle(r.salleId).num, r.parts.map(p => p.classe + ' · ' + (p.matiere || 'Épreuve')).join('\n'), nomsSurv(r.surv.filter(x => x !== v.id), r.crenAutres)]) };
  });
}
const placesTriees = g => uniqEtus(g.places || []).sort((a, b) => nomTri(a.nom).localeCompare(nomTri(b.nom), 'fr'));
const titreGroupe = g => g.merged ? `Salle ${salle(g.salleId).num} — ${libDemi(g.demi)} (même plan toute la semaine)` : `Salle ${salle(g.salleId).num} — ${libJour(g.jour)} · ${m2h(g.a0)}–${m2h(g.a1)}`;
const sousGroupe = g => g.merged ? [...new Set(g.parts.map(p => p.classe))].map(c => `${c} (${uniqEtus(g.places.filter(p => p.classe === c)).length} étu.)`).join(' + ') + ' · Surveillance : ' + nomsSurv(g.surv) : g.parts.map(p => `${p.classe} · ${p.matiere || 'Épreuve'} (${m2h(p.a0)}–${m2h(p.a1)}, ${p.n} étu.)`).join(' + ') + ' · Surveillance : ' + nomsSurv(g.surv);
function blocsPlans() {
  return grpSrc().map(g => { const L = uniqEtus(g.places || []).sort((a, b) => a.s - b.s);
    return { titre: titreGroupe(g), sous: sousGroupe(g), cols: ['Place', 'Étudiant', 'Classe'], rows: L.map(p => [String(p.s + 1), nomTri(p.nom), p.classe]), couleurs: L.map(p => couleur(p.classe)), vide: '—' }; });
}
function blocsRepartition() {
  const s = S(), O = s.optim, out = [];
  s.classes.forEach(c => s.epreuves.filter(e => e.classe === c.classe).forEach(e => {
    const G = O.groupes.filter(g => g.parts.some(p => p.epId === e.id));
    const L = [].concat(...G.map(g => (g.places || []).filter(p => p.epId === e.id).map(p => ({ nom: p.nom, salle: salle(g.salleId).num, place: p.s + 1 })))).sort((a, b) => nomTri(a.nom).localeCompare(nomTri(b.nom), 'fr'));
    out.push({ titre: `${c.classe} — ${e.matiere || 'Épreuve'}`, coul: couleur(c.classe), sous: `${libJour(e.jour)} · ${e.debut}–${e.fin}` + (G.length ? '' : ' · épreuve non optimisée : ' + e.salles.map(sa => 'salle ' + salle(sa.id).num).join(', ')),
      cols: ['Étudiant', 'Salle', 'Place'], rows: L.map(p => [nomTri(p.nom), 'Salle ' + p.salle, String(p.place)]), couleurs: L.map(() => couleur(c.classe)), vide: 'Pas de placement nominatif pour cette épreuve.' });
  }));
  return out;
}

/* ----- Excel ----- */
const bord = c => { const l = { style: 'thin', color: { rgb: c } }; return { top: l, bottom: l, left: l, right: l }; };
const XST = {
  T: { font: { name: 'Calibri', bold: true, sz: 16, color: { rgb: 'FFFFFF' } }, fill: { patternType: 'solid', fgColor: { rgb: '1A4E8A' } }, alignment: { vertical: 'center', indent: 1 } },
  ST: { font: { name: 'Calibri', italic: true, sz: 10, color: { rgb: 'DCE6F4' } }, fill: { patternType: 'solid', fgColor: { rgb: '1A4E8A' } }, alignment: { vertical: 'center', indent: 1 } },
  O: { fill: { patternType: 'solid', fgColor: { rgb: 'F26522' } } },
  B: { font: { name: 'Calibri', bold: true, sz: 13, color: { rgb: '1A4E8A' } }, alignment: { vertical: 'bottom' }, border: { bottom: { style: 'medium', color: { rgb: 'F26522' } } } },
  BS: { font: { name: 'Calibri', italic: true, sz: 10, color: { rgb: '64748B' } }, alignment: { vertical: 'top', wrapText: true } },
  H: { font: { name: 'Calibri', bold: true, sz: 11, color: { rgb: 'FFFFFF' } }, fill: { patternType: 'solid', fgColor: { rgb: '1A4E8A' } }, alignment: { vertical: 'center', wrapText: true, indent: 1 }, border: bord('1A4E8A') },
  D1: { font: { name: 'Calibri', sz: 10.5, color: { rgb: '0E1A2B' } }, alignment: { vertical: 'top', wrapText: true, indent: 1 }, border: bord('DCE3ED') },
  D2: { font: { name: 'Calibri', sz: 10.5, color: { rgb: '0E1A2B' } }, fill: { patternType: 'solid', fgColor: { rgb: 'F4F7FB' } }, alignment: { vertical: 'top', wrapText: true, indent: 1 }, border: bord('DCE3ED') },
  V: { font: { name: 'Calibri', italic: true, sz: 10, color: { rgb: '94A3B8' } } }
};
function feuille(titre, blocs, largeurs) {
  const n = largeurs.length, aoa = [], st = [], hts = [], merges = [];
  const ligne = (vals, style, h, fus, coul, fonds) => { const r = aoa.length; aoa.push(vals); st.push({ style, coul, fonds }); hts.push(h); if (fus) merges.push({ s: { r, c: 0 }, e: { r, c: n - 1 } }); };
  ligne([`${S().titre || 'Simulation'} — ${titre}`], 'T', 32, true);
  ligne([`HECG · ${semaineTxt()} · exporté le ${new Date().toLocaleString('fr-FR')}`], 'ST', 18, true);
  ligne([''], 'O', 5, true);
  ligne([], null, 12);
  blocs.forEach(b => {
    ligne([b.titre], 'B', 24, true);
    if (b.sous) ligne([b.sous], 'BS', Math.max(16, 14 * Math.ceil(b.sous.length / (largeurs.reduce((t, w) => t + w, 0) * 1.1))), true);
    ligne(b.cols, 'H', 22);
    if (!b.rows.length) ligne([b.vide || '—'], 'V', 18, true);
    b.rows.forEach((row, i) => {
      const nl = Math.max(1, ...row.map((v, c) => String(v == null ? '' : v).split('\n').reduce((t, l) => t + Math.max(1, Math.ceil(l.length / Math.max(6, (largeurs[c] || 12) - 3))), 0)));
      ligne(row, i % 2 ? 'D2' : 'D1', 15 * nl + 5, false, b.couleurs && b.couleurs[i], b.fonds && b.fonds[i]);
    });
    ligne([], null, 14);
  });
  const ws = XS.utils.aoa_to_sheet(aoa);
  st.forEach((x, r) => {
    if (!x.style) return;
    for (let c = 0; c < n; c++) {
      const a = XS.utils.encode_cell({ r, c }); if (!ws[a]) ws[a] = { t: 's', v: '' };
      const sty = JSON.parse(JSON.stringify(XST[x.style]));
      if (c === 0 && x.coul) sty.border = Object.assign({}, sty.border, { left: { style: 'thick', color: { rgb: x.coul.slice(1).toUpperCase() } } });
      if (x.fonds && x.fonds[c]) sty.fill = { patternType: 'solid', fgColor: { rgb: x.fonds[c].slice(1).toUpperCase() } };
      ws[a].s = sty;
    }
  });
  ws['!merges'] = merges; ws['!cols'] = largeurs.map(w => ({ wch: w })); ws['!rows'] = hts.map(h => (h ? { hpt: h } : {}));
  ws['!ref'] = XS.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: aoa.length - 1, c: n - 1 } });
  return ws;
}
async function exportExcel() {
  try {
    msg('Préparation du fichier Excel…');
    await libExcel();
    const s = S(), wb = XS.utils.book_new(), version = s.optim ? 'optim' : 'init';
    const stat = s.optim ? 'Optimisée' : s.statut === 'terminee' ? 'Semaine terminée' : 'En construction';
    XS.utils.book_append_sheet(wb, feuille('Synthèse', [
      { titre: 'Simulation', cols: ['Élément', 'Valeur'], rows: [['Titre', s.titre], ['Semaine', semaineTxt()], ['Plage horaire', s.hDebut + ' – ' + s.hFin], ['Statut', stat], ['Épreuves', String(s.epreuves.length)], ['Encadrement', '1 surveillant par salle']] },
      { titre: 'Classes', cols: ['Classe', 'Étudiants'], rows: s.classes.map(c => [c.classe, String(effectif(c.classe))]), couleurs: s.classes.map(c => couleur(c.classe)), vide: 'Aucune classe.' },
      { titre: 'Salles', cols: ['Salle', 'Places'], rows: s.salles.map(x => ['Salle ' + x.num + ' — ' + x.campus, String(capSalle(x.id))]), vide: 'Aucune salle.' }
    ], [36, 60]), 'Synthèse');
    const lj = Array.from({ length: s.nbJours }, (_, j) => libJour(j));
    XS.utils.book_append_sheet(wb, feuille('Disponibilités des surveillants', [{ titre: 'Disponibilités de la semaine', cols: ['Surveillant'].concat(lj),
      rows: s.surveillants.map(v => [v.nom].concat(lj.map((_, j) => dispoTexte(v, j)))), vide: 'Aucun surveillant.' }], [30].concat(lj.map(() => 20))), 'Disponibilités');
    [['salle', 'Par salle'], ['classe', 'Par classe'], ['surv', 'Par surveillant']].forEach(([v, l]) => {
      const B = sections(v, '', version);
      XS.utils.book_append_sheet(wb, feuille('État ' + LIBV[v] + (version === 'optim' ? ' (après optimisation)' : ''), B, B.length ? B[0].larg : [18, 15, 40, 12, 30]), l);
    });
    if (s.optim) {
      XS.utils.book_append_sheet(wb, feuille('Plans de classe', blocsPlans(), [10, 38, 24]), 'Plans de classe');
      XS.utils.book_append_sheet(wb, feuille('Répartition nominative', blocsRepartition(), [38, 16, 10]), 'Répartition');
    }
    XS.writeFile(wb, nomFichier('export', 'xlsx'));
    msg('Fichier Excel téléchargé ✓');
  } catch (e) { msg('Export Excel impossible : ' + e.message, false); }
}

/* ----- PDF ----- */
const PW = 297, PH = 210, MX = 14, TOP = 38;
const pdfT = t => String(t == null ? '' : t).replace(/→/g, '->').replace(/[–—]/g, '-').replace(/[‘’]/g, "'").replace(/…/g, '...').replace(/œ/g, 'oe').replace(/Œ/g, 'OE').replace(/ı/g, 'i').replace(/ł/g, 'l').replace(/Ł/g, 'L').replace(/đ/g, 'd').replace(/Đ/g, 'D').replace(/[^\n\x20-\xFF]/g, c => c.normalize('NFD').replace(/[\u0300-\u036f]/g, '')).replace(/[^\n\x20-\x7E\xA0-\xFF]/g, '');
async function pdfNouveau() {
  msg('Préparation du PDF…');
  const J = await libPdf(), lg = await logo();
  return { doc: new J({ orientation: 'landscape', unit: 'mm', format: 'a4' }), lg };
}
function pdfHabiller(doc, lg, titre, F = 'helvetica', tx = pdfT) {
  const n = doc.getNumberOfPages(), edite = new Date().toLocaleDateString('fr-FR');
  for (let i = 1; i <= n; i++) {
    doc.setPage(i);
    let x = MX;
    if (lg) { const h = 17, w = h / lg.r; doc.addImage(lg.url, 'PNG', MX, 6, w, h, 'logoHECG'); x = MX + w + 6; }
    else { doc.setFont(F, 'bold'); doc.setFontSize(22); doc.setTextColor(26, 78, 138); doc.text('HECG', MX, 18); doc.setFillColor(242, 101, 34); doc.circle(MX + 27.5, 16.6, 1.7, 'F'); x = MX + 35; }
    doc.setFont(F, 'bold'); doc.setFontSize(16); doc.setTextColor(26, 78, 138); doc.text(tx(titre), x, 14);
    doc.setFont(F, 'normal'); doc.setFontSize(9.5); doc.setTextColor(100, 116, 139); doc.text(tx((S().titre || '') + '  ·  ' + semaineTxt()), x, 20.5);
    doc.setFillColor(26, 78, 138); doc.rect(0, 27, PW, 1.3, 'F'); doc.setFillColor(242, 101, 34); doc.rect(0, 28.3, PW * 0.32, 1.3, 'F');
    doc.setDrawColor(227, 234, 243); doc.setLineWidth(0.3); doc.line(MX, PH - 12, PW - MX, PH - 12);
    doc.setFontSize(8); doc.setTextColor(125, 138, 156); doc.text(tx('HECG  ·  hecg.fr  ·  édité le ' + edite), MX, PH - 6.5);
    doc.text(`Page ${i} / ${n}`, PW - MX, PH - 6.5, { align: 'right' });
  }
}
function pdfTitreSection(doc, y, b) {
  if (y > PH - 48) { doc.addPage(); y = TOP + 2; }
  doc.setFillColor(...(b.coul ? RGB(b.coul) : [242, 101, 34])); doc.roundedRect(MX, y - 4.6, 1.8, 6.4, 0.8, 0.8, 'F');
  doc.setFont(doc.__F || 'helvetica', 'bold'); doc.setFontSize(13); doc.setTextColor(26, 78, 138); doc.text(pdfT(b.titre), MX + 5, y);
  y += 5.5;
  if (b.sous) { doc.setFont(doc.__F || 'helvetica', 'normal'); doc.setFontSize(8.8); doc.setTextColor(100, 116, 139); const L = doc.splitTextToSize(pdfT(b.sous), PW - 2 * MX - 5); doc.text(L, MX + 5, y); y += L.length * 4; }
  return y + 2;
}
function pdfSection(doc, y, b, opts) {
  y = pdfTitreSection(doc, y, b);
  if (!b.rows.length) { doc.setFont('helvetica', 'italic'); doc.setFontSize(9.5); doc.setTextColor(148, 163, 184); doc.text(pdfT(b.vide || '—'), MX + 5, y + 3); return y + 14; }
  doc.autoTable(Object.assign({
    startY: y, head: [b.cols.map(pdfT)], body: b.rows.map(r => r.map(pdfT)), theme: 'grid',
    margin: { left: MX, right: MX, top: TOP, bottom: 17 },
    styles: { font: doc.__F || 'helvetica', fontSize: 9.2, cellPadding: { top: 3, bottom: 3, left: 3.5, right: 3 }, lineColor: [221, 228, 238], lineWidth: 0.2, textColor: [14, 26, 43], valign: 'middle', overflow: 'linebreak' },
    headStyles: { fillColor: [26, 78, 138], textColor: 255, fontStyle: 'bold', fontSize: 9.2 },
    alternateRowStyles: { fillColor: [244, 247, 251] },
    didDrawCell: d => { if (d.section === 'body' && d.column.index === 0 && b.couleurs && b.couleurs[d.row.index]) { doc.setFillColor(...RGB(b.couleurs[d.row.index])); doc.rect(d.cell.x, d.cell.y, 1.5, d.cell.height, 'F'); } }
  }, opts || {}));
  return doc.lastAutoTable.finalY + 12;
}
async function pdfEtat() {
  try {
    const { doc, lg } = await pdfNouveau(), s = S(), version = s.optim ? X.etatVersion : 'init';
    const B = sections(X.etatVue, X.etatFiltre, version); let y = TOP + 4;
    if (!B.length) { msg('Rien à exporter dans cette vue.', false); return; }
    B.forEach(b => { y = pdfSection(doc, y, b); });
    pdfHabiller(doc, lg, 'État ' + LIBV[X.etatVue] + (version === 'optim' ? ' (après optimisation)' : ''));
    doc.save(nomFichier('état ' + LIBV[X.etatVue], 'pdf')); msg('PDF téléchargé ✓');
  } catch (e) { msg('Export PDF impossible : ' + e.message, false); }
}
// Écrit des blocs [{ t, gras, coul }] dans un cadre (mm) à la plus grande taille où TOUT le texte tient : retour à la ligne aux espaces et tirets, jamais de coupe
function pdfCadre(doc, B, x, y, w, h, max, centre) {
  const F = doc.__F || 'helvetica', IL = 0.3528 * 1.12; B = B.map(b => Object.assign({}, b, { M: pdfT(b.t).match(/[^\s-]+-*|-+/g) || [], T: pdfT(b.t) })).filter(b => b.M.length); if (!B.length) return;
  const lignes = fs => { const out = []; for (const b of B) { doc.setFont(F, b.gras ? 'bold' : 'normal'); doc.setFontSize(fs); let l = '', pos = 0;
      for (const m of b.M) { const i = b.T.indexOf(m, pos), esp = i > pos ? ' ' : ''; pos = i + m.length; if (doc.getTextWidth(m) > w) return null;
        if (l && doc.getTextWidth(l + esp + m) > w) { out.push([l, b]); l = m; } else l += (l ? esp : '') + m; }
      out.push([l, b]); } return out; };
  let fs = max, L = null; for (; fs > 1.5; fs -= 0.1) { L = lignes(fs); if (L && L.length * fs * IL <= h) break; } if (!L) return;
  const y0 = y + (h - L.length * fs * IL) / 2; L.forEach(([t, b], i) => { doc.setFont(F, b.gras ? 'bold' : 'normal'); doc.setFontSize(fs); doc.setTextColor(...b.coul); doc.text(t, centre ? x + w / 2 : x, y0 + (i + 0.8) * fs * IL, centre ? { align: 'center' } : {}); });
}
function pdfPlanSalle(doc, g, y, haut) {
  const P = sieges(g.salleId), zw = PW - 2 * MX, zh = haut || 108, k0 = Math.min(zw / P.W, zh / P.H), k = Math.min(zw / P.W, k0 * (P.plan ? 1.5 : 4)), ky = P.plan ? k0 : Math.min(zh / P.H, k0 * 1.5), w = P.W * k, h = P.H * ky, ox = MX + (zw - w) / 2, oy = y;
  if (!P.plan) P.L.forEach(a => { a.h += 13; });   // à l'impression : bureaux plus hauts, moins de vide entre les rangées
  const occ = {}; uniqEtus(g.places || []).forEach(p => (occ[p.s] = occ[p.s] || []).push(p));
  doc.setDrawColor(26, 78, 138); doc.setLineWidth(0.8); doc.roundedRect(ox, oy, w, h, 1.5, 1.5, 'S');
  doc.setFillColor(51, 65, 85); const hb = Math.max(1.4, Math.min(3.8, Math.min(P.prof ? P.prof.y : 99, ...P.L.map(a => a.y)) * ky - 0.8)); doc.rect(ox + w * 0.3, oy, w * 0.4, hb, 'F');
  doc.setFont(doc.__F || 'helvetica', 'bold'); if (hb > 1.7) { doc.setFontSize(Math.min(7, hb / 0.3528 * 0.75)); doc.setTextColor(255, 255, 255); doc.text('TABLEAU', ox + w / 2, oy + hb * 0.73, { align: 'center' }); }
  if (P.prof) { const q = P.prof, sv = (g.surv || []).map(x => (surv(x) || { nom: '?' }).nom + (g.cren && g.cren[x] ? ' (' + g.cren[x][0] + '-' + g.cren[x][1] + ')' : '')).join(' · ');
    doc.setFillColor(239, 246, 255); doc.setDrawColor(26, 78, 138); doc.setLineWidth(0.5); doc.roundedRect(ox + q.x * k, oy + q.y * ky, q.w * k, q.h * ky, 1.2, 1.2, 'FD');
    const ph = q.h * ky, tt = Math.min(3, ph * 0.38); pdfCadre(doc, [{ t: 'BUREAU DU SURVEILLANT', gras: true, coul: [26, 78, 138] }], ox + q.x * k + 1, oy + q.y * ky + 0.4, q.w * k - 2, tt, 6, true);
    pdfCadre(doc, [{ t: g.pose ? 'Face au tableau' : sv || 'Aucun surveillant affecté', gras: true, coul: [14, 26, 43] }], ox + q.x * k + 1, oy + q.y * ky + 0.4 + tt, q.w * k - 2, ph - tt - 0.8, 8, true); }
  bureaux(g.salleId).desks.filter(d => d.length >= 2 && d.every(i => P.L[i])).forEach(d => { const S2 = d.map(i => P.L[i]);
    const x0 = Math.min(...S2.map(a => a.x)) - 3, y0 = Math.min(...S2.map(a => a.y)) - 3, x1 = Math.max(...S2.map(a => a.x + a.w)) + 3, y1 = Math.max(...S2.map(a => a.y + a.h)) + 3;
    doc.setFillColor(241, 245, 249); doc.setDrawColor(148, 163, 184); doc.setLineWidth(0.35); doc.roundedRect(ox + x0 * k, oy + y0 * ky, (x1 - x0) * k, (y1 - y0) * ky, 1.2, 1.2, 'FD'); });
  const plusieurs = new Set((g.places || []).map(p => p.classe)).size > 1;   // une seule classe : inutile de la répéter sur chaque place
  P.L.forEach((st, i) => {
    const x = ox + st.x * k, yy = oy + st.y * ky, sw = st.w * k, sh = st.h * ky, o = occ[i] || [], autre = !!X.focClasse && o.length && !o.some(p => p.classe === X.focClasse);
    if (o.length) {
      const c = autre ? '#cbd5e1' : couleur(o[0].classe), tt = !autre && o.some(estTT);
      doc.setFillColor(...(tt ? [254, 240, 138] : PALE(c, 0.88))); doc.setDrawColor(...PALE(c, 0.45)); doc.setLineWidth(0.25); doc.roundedRect(x, yy, sw, sh, 0.9, 0.9, 'FD');
      doc.setFillColor(...RGB(c)); doc.rect(x, yy, 1.2, sh, 'F');
    } else {
      doc.setFillColor(248, 250, 252); doc.setDrawColor(203, 213, 225); doc.setLineWidth(0.2); doc.setLineDashPattern([0.8, 0.8], 0); doc.roundedRect(x, yy, sw, sh, 0.9, 0.9, 'FD'); doc.setLineDashPattern([], 0);
    }
    const tx = x + 2, tw = sw - 2.7, hn = Math.min(3.2, sh * 0.24), fn = hn / 0.3528 / 1.15;   // ligne du haut : numéro de place (+ horaires du tiers temps)
    doc.setFont(doc.__F || 'helvetica', 'bold'); doc.setFontSize(fn); doc.setTextColor(120, 132, 150); doc.text(String(i + 1), tx, yy + 0.3 + hn * 0.8);
    if (o.length) {
      const p = o[0], nt = nomTri(p.nom).split(' '), up = nt.filter(m => /[A-ZÀ-Þ]/.test(m) && m === m.toUpperCase()), lo = nt.filter(m => !up.includes(m)), enc = autre ? [120, 132, 150] : [14, 26, 43];
      if (estTT(p) && !g.merged) { const P = g.parts.find(q => q.epId === p.epId) || g, h = heuresTT(P.a0, P.a1); doc.setFontSize(fn * 0.9); doc.setTextColor(133, 77, 14); doc.text(pdfT(m2h(h[0]) + '-' + m2h(h[1])), tx + tw, yy + 0.3 + hn * 0.8, { align: 'right' }); }
      const hc = !X.focClasse && !g.pose && (o.length > 1 || (sh >= 8.5 && plusieurs)) ? Math.min(3, sh * 0.22) : 0, tt = estTT(p) ? ' (TT)' : '';
      pdfCadre(doc, up.length && lo.length ? [{ t: up.join(' '), gras: true, coul: enc }, { t: lo.join(' ') + tt, coul: enc }] : [{ t: nt.join(' ') + tt, gras: true, coul: enc }], tx, yy + 0.3 + hn, tw, sh - hn - hc - 0.7, 9.5);
      if (hc) pdfCadre(doc, [{ t: p.classe + (o.length > 1 ? ' (+' + (o.length - 1) + ')' : ''), coul: [90, 105, 125] }], tx, yy + sh - hc - 0.3, tw, hc, 7);
    }
  });
  return oy + h + 8;
}
async function pdfPlans(k) {
  try {
    const fus = fusionVue(), GG = fus ? grpVue() : grpSrc(), G = k != null ? [String(k)[0] === 'm' ? X.mergeG[+String(k).slice(1)] : GG[k]] : GG;
    const { doc, lg } = await pdfNouveau();
    G.forEach((g, gi) => {
      if (gi) doc.addPage();
      let y = pdfTitreSection(doc, TOP + 4, { titre: titreGroupe(g), sous: sousGroupe(g) });
      // légende des classes
      let lx = MX + 5; doc.setFontSize(8.5);
      (g.merged ? [...new Set(g.parts.map(p => p.classe))].map(c => ({ classe: c, n: uniqEtus(g.places.filter(p => p.classe === c)).length })) : g.parts).forEach(p => { const t = pdfT(`${p.classe} (${p.n})`), tw = doc.getTextWidth(t) + 9; if (lx + tw > PW - MX && lx > MX + 5) { lx = MX + 5; y += 6.4; } doc.setFillColor(...PALE(couleur(p.classe), 0.85)); doc.roundedRect(lx, y - 3.4, tw, 5.4, 2.7, 2.7, 'F'); doc.setFillColor(...RGB(couleur(p.classe))); doc.circle(lx + 3, y - 0.7, 1.1, 'F'); doc.setFont('helvetica', 'bold'); doc.setTextColor(14, 26, 43); doc.text(t, lx + 5.5, y + 0.4); lx += tw + 3; });
      y = pdfPlanSalle(doc, g, y + 5, PH - 16 - y - 5);
      const L = placesTriees(g), moitie = Math.ceil(L.length / 2), body = [];
      for (let i = 0; i < moitie; i++) { const a = L[i], b = L[i + moitie]; body.push([nomTri(a.nom), a.classe, String(a.s + 1)].concat(b ? [nomTri(b.nom), b.classe, String(b.s + 1)] : ['', '', ''])); }
      if (y > PH - 40) { doc.addPage(); y = TOP + 4; }
      pdfSection(doc, y, { titre: 'Liste alphabétique', cols: ['Étudiant', 'Classe', 'Place', 'Étudiant', 'Classe', 'Place'], rows: body, vide: 'Aucun étudiant placé.' },
        { styles: { fontSize: 8.4, cellPadding: { top: 1.8, bottom: 1.8, left: 3, right: 3 }, lineColor: [221, 228, 238], lineWidth: 0.2, textColor: [14, 26, 43] }, columnStyles: { 2: { halign: 'center', fontStyle: 'bold', cellWidth: 16 }, 5: { halign: 'center', fontStyle: 'bold', cellWidth: 16 } } });
    });
    pdfHabiller(doc, lg, k != null ? 'Plan de classe' : 'Plans de classe');
    doc.save(nomFichier(k != null ? 'plan salle ' + salle(G[0].salleId).num + ' ' + JOURS[G[0].jour] : 'plans de classe', 'pdf')); msg('PDF téléchargé ✓');
  } catch (e) { msg('Export PDF impossible : ' + e.message, false); }
}
async function pdfRepartition() {
  try {
    const { doc, lg } = await pdfNouveau();
    blocsRepartition().forEach((b, i) => { if (i) doc.addPage(); pdfSection(doc, TOP + 4, b, { columnStyles: { 2: { halign: 'center', fontStyle: 'bold', cellWidth: 24 } } }); });
    pdfHabiller(doc, lg, 'Répartition nominative des étudiants');
    doc.save(nomFichier('répartition nominative', 'pdf')); msg('PDF téléchargé ✓');
  } catch (e) { msg('Export PDF impossible : ' + e.message, false); }
}
// Feuilles d'émargement par épreuve (une page par épreuve et par salle) : matière, candidat, horaires (TT), surveillant, signature
function blocsEmargEpreuves() {
  const s = S(), R = vueEDT() ? { groupes: X.edtG || (X.edtG = groupesEDT()), epIds: s.epreuves.filter(e => !estOral(e) && e.salles.length).map(e => e.id) } : (s.optim || X.prop), out = [];
  s.epreuves.slice().sort((a, b) => a.jour - b.jour || h2m(a.debut) - h2m(b.debut) || a.classe.localeCompare(b.classe, 'fr')).forEach(e => {
    const a0 = h2m(e.debut), a1 = h2m(e.fin), salles = [];
    if (R && R.epIds.includes(e.id)) R.groupes.forEach(g => { const L = (g.places || []).filter(p => p.epId === e.id).concat((g.restants || []).filter(p => p.epId === e.id).map(p => Object.assign({ classe: e.classe, s: null }, p)));
      if (L.length) salles.push({ salleId: g.salleId, surv: (g.surv || []).filter(x => ov(...fenG(g, x), h2m(e.debut), h2m(e.fin))), g, L }); });
    else { const pt = partage(e), E = presents(e.classe).slice().sort((x, y) => nomTri(x.nom).localeCompare(nomTri(y.nom), 'fr')); let k = 0;
      e.salles.forEach((sa, i) => { const n = i === e.salles.length - 1 ? E.length - k : (pt[sa.id] || 0); salles.push({ salleId: sa.id, surv: sa.surv || [], L: E.slice(k, k + n).map(x => ({ id: x.id, nom: x.nom, classe: e.classe, s: null })) }); k += n; });
      if (!e.salles.length) salles.push({ salleId: '', surv: [], L: E.map(x => ({ id: x.id, nom: x.nom, classe: e.classe, s: null })) }); }
    salles.forEach(x => {
      const L = x.L.slice().sort((p, q) => nomTri(p.nom).localeCompare(nomTri(q.nom), 'fr')), nT = L.filter(estTT).length;
      out.push({ e, salleId: x.salleId, titre: `${libJour(e.jour)} · ${x.salleId ? 'Salle ' + salle(x.salleId).num : 'Sans salle'} — ${e.matiere || 'Épreuve'}${estOral(e) ? ' (oral)' : ''}`, coul: couleur(e.classe),
        sous: `${e.classe} · ${e.debut}–${e.fin} · Surveillant(s) : ${nomsSurv(x.surv, x.g)}${nT ? ` · ${nT} candidat(s) en tiers temps (TT)` : ''}`,
        cols: ['N°', 'Candidat', 'Classe', 'Place', 'Horaires', 'Émargement'],
        rows: L.map((p, i) => [String(i + 1), nomTri(p.nom) + (estTT(p) ? '  (TT)' : ''), p.classe, p.s == null ? '—' : String(p.s + 1), horaires(p, a0, a1), '']),
        tt: L.map(estTT), couleurs: L.map(p => couleur(p.classe)), surv: nomsSurv(x.surv, x.g), vide: 'Aucun candidat.' });
    });
  });
  // ordre : jour, puis salle, puis heure de l'épreuve
  return out.sort((a, b) => a.e.jour - b.e.jour || salle(a.salleId).num.localeCompare(salle(b.salleId).num, 'fr', { numeric: true }) || h2m(a.e.debut) - h2m(b.e.debut) || a.e.classe.localeCompare(b.e.classe, 'fr'));
}
async function pdfEmargEpreuves() {
  try {
    const R = vueEDT() ? null : (S().optim || X.prop);
    if (R) { const pb = [], nS = aPourvoir0(R), N = nonRepresentes(R, R.groupes);
      if (nS) pb.push(`${nS} salle(s)·jour sans surveillance complète`);
      if (N.sansPlace.length + N.hors.length) pb.push(`${N.sansPlace.length + N.hors.length} étudiant(s) sans place ou hors plan`);
      if (!S().optim) pb.push('proposition non appliquée');
      if (pb.length && !confirm('Points à vérifier avant d’imprimer :\n• ' + pb.join('\n• ') + '\n\nGénérer quand même toutes les feuilles ?')) return; }
    const B = blocsEmargEpreuves(); if (!B.length) { msg('Aucune épreuve.', false); return; }
    const J = await libPdf(), lg = await logo(), doc = new J({ orientation: 'portrait', unit: 'mm', format: 'a4' });
    const pw = doc.internal.pageSize.getWidth(), ph = doc.internal.pageSize.getHeight(), mx = 12;
    B.forEach((b, i) => {
      if (i) doc.addPage();
      let y = 40;
      doc.setFillColor(...RGB(b.coul)); doc.roundedRect(mx, y - 5, 1.8, 7, 0.8, 0.8, 'F');
      doc.setFont('helvetica', 'bold'); doc.setFontSize(14); doc.setTextColor(26, 78, 138); doc.text(pdfT(b.titre), mx + 5, y); y += 6;
      doc.setFont('helvetica', 'normal'); doc.setFontSize(9.5); doc.setTextColor(71, 85, 105); const L = doc.splitTextToSize(pdfT(b.sous), pw - 2 * mx - 5); doc.text(L, mx + 5, y); y += L.length * 4.4 + 2;
      doc.autoTable({ startY: y, head: [b.cols.map(pdfT)], body: b.rows.map(r => r.map(pdfT)), theme: 'grid', margin: { left: mx, right: mx, top: 34, bottom: 40 },
        styles: { font: 'helvetica', fontSize: 9.5, minCellHeight: 10, cellPadding: { top: 2, bottom: 2, left: 2.5, right: 2 }, lineColor: [203, 213, 225], lineWidth: 0.25, textColor: [14, 26, 43], valign: 'middle' },
        headStyles: { fillColor: [26, 78, 138], textColor: 255, fontStyle: 'bold' },
        columnStyles: { 0: { halign: 'center', cellWidth: 10 }, 2: { cellWidth: 26 }, 3: { halign: 'center', cellWidth: 14 }, 4: { cellWidth: 32, fontStyle: 'bold' }, 5: { cellWidth: 52 } },
        didParseCell: d => { if (d.section === 'body' && b.tt[d.row.index]) { d.cell.styles.fillColor = [254, 240, 138]; if (d.column.index === 4) d.cell.styles.textColor = [133, 77, 14]; } },
        didDrawCell: d => { if (d.section === 'body' && d.column.index === 0) { doc.setFillColor(...RGB(b.couleurs[d.row.index])); doc.rect(d.cell.x, d.cell.y, 1.3, d.cell.height, 'F'); } } });
      let yf = doc.lastAutoTable.finalY + 8; if (yf > ph - 42) { doc.addPage(); yf = 40; }
      doc.setFont('helvetica', 'normal'); doc.setFontSize(9); doc.setTextColor(71, 85, 105);
      doc.text(pdfT(`Présents : ......  /  ${b.rows.length}      Absents : ......`), mx, yf);
      doc.setDrawColor(148, 163, 184); doc.setLineWidth(0.3); doc.roundedRect(pw - mx - 80, yf - 4, 80, 24, 1.5, 1.5, 'S');
      doc.setFont('helvetica', 'bold'); doc.text(pdfT('Signature du surveillant'), pw - mx - 77, yf + 1); doc.setFont('helvetica', 'normal'); doc.text(doc.splitTextToSize(pdfT(b.surv), 74)[0] || '', pw - mx - 77, yf + 5.5);
    });
    const n = doc.getNumberOfPages(), ed = new Date().toLocaleDateString('fr-FR');
    for (let i = 1; i <= n; i++) { doc.setPage(i);
      let x = mx; if (lg) { const h = 16, w = h / lg.r; doc.addImage(lg.url, 'PNG', mx, 5, w, h, 'logoHECG'); x = mx + w + 5; }
      else { doc.setFont('helvetica', 'bold'); doc.setFontSize(20); doc.setTextColor(26, 78, 138); doc.text('HECG', mx, 16); doc.setFillColor(242, 101, 34); doc.circle(mx + 25, 14.6, 1.6, 'F'); x = mx + 32; }
      doc.setFont('helvetica', 'bold'); doc.setFontSize(14); doc.setTextColor(26, 78, 138); doc.text(pdfT('Feuille d\'émargement'), x, 13);
      doc.setFont('helvetica', 'normal'); doc.setFontSize(8.5); doc.setTextColor(100, 116, 139); doc.text(pdfT((S().titre || '') + '  ·  ' + semaineTxt()), x, 19);
      doc.setFillColor(26, 78, 138); doc.rect(0, 25, pw, 1.2, 'F'); doc.setFillColor(242, 101, 34); doc.rect(0, 26.2, pw * 0.32, 1.2, 'F');
      doc.setFontSize(7.5); doc.setTextColor(125, 138, 156); doc.text(pdfT('HECG · hecg.fr · édité le ' + ed + ' · TT = tiers temps (+1/3 : après l\'épreuve le matin, avant l\'après-midi)'), mx, ph - 6); doc.text(`Page ${i} / ${n}`, pw - mx, ph - 6, { align: 'right' }); }
    doc.save(nomFichier('émargement par épreuve', 'pdf')); msg('PDF téléchargé ✓');
  } catch (e) { msg('Export PDF impossible : ' + e.message, false); }
}
async function pdfEmargement(k) {
  try {
    const { doc, lg } = await pdfNouveau(), GG = vueEDT() || !S().optim ? grpSrc() : S().optim.groupes;
    (k != null ? [GG[k]] : GG).forEach((g, i) => {
      if (i) doc.addPage();
      const L = uniqEtus(g.places || []).sort((a, b) => a.classe.localeCompare(b.classe, 'fr') || nomTri(a.nom).localeCompare(nomTri(b.nom), 'fr'));
      pdfSection(doc, TOP + 4, { titre: 'Émargement — ' + titreGroupe(g), sous: sousGroupe(g), cols: ['Place', 'Étudiant', 'Classe', 'Horaires', 'Signature à l\'arrivée', 'Heure de sortie'],
        rows: L.map(p => [String(p.s + 1), nomTri(p.nom) + (estTT(p) ? '  (TT)' : ''), p.classe, creneauxEtu(g, p), '', '']), couleurs: L.map(p => couleur(p.classe)), vide: 'Aucun étudiant placé.' },
        { styles: { fontSize: 9, minCellHeight: 9, cellPadding: { top: 2, bottom: 2, left: 3.5, right: 3 }, lineColor: [221, 228, 238], lineWidth: 0.2, textColor: [14, 26, 43], valign: 'middle' },
          columnStyles: { 0: { halign: 'center', fontStyle: 'bold', cellWidth: 16 }, 3: { cellWidth: 58 }, 4: { cellWidth: 62 }, 5: { cellWidth: 30 } } });
    });
    pdfHabiller(doc, lg, 'Listes d\'émargement');
    doc.save(nomFichier('émargement', 'pdf')); msg('PDF téléchargé ✓');
  } catch (e) { msg('Export PDF impossible : ' + e.message, false); }
}

window.EXSIM = { _t: { optimiser: p => optimiser(p), analyse: () => analyse(), X }, liste, nouveau, ouvrir, dupliquer, supprimer, fermer: () => fermerUI(false), onglet, enregistrer, terminer, rouvrir,
  set, setLundi, setJours, ajoutSurv, retirerSurv, dispoEdit, dispoMode, dispoSauver, dCren, dSugg, oVue, dPlage, dPlageAjout, dPlageSuppr, filtreClasse, classe, toutesClasses, salle: salleCoche, campus,
  choixClasse, clicCal, editer, glisser, ajoutLibre, dSet, dSalle, dEff, dSurv, dValider, dSupprimer, dAnnuler, dDupliquer, dupRapide, dForm, suiviForm, docChoisir, docRetirer, docImprime, valider, relancer, setRelances, suiviManq: v => { X.suiviManq = v; rendreCorps(); },
  jourVue: k => { X.jourVue = k; rendreCorps(); }, gVue: k => { X.gVue = k; rendreCorps(); }, exportGrille, svFiltre: v => { X.svFiltre = v; garderScroll(); }, svCoul, svCoulAuto, svCoulVider, svCoulListe, svCoulReprendre, roleEdit, roleChoix: i => { if (X.roleEdit && X._roles[i]) { X.roleEdit.role = X._roles[i]; garderScroll(); } }, roleCase, roleJour, roleOter, roleDefSet, roleDefDel, roleDefAdd, bkRoleSet: i => { X.bkRole = (rolesCat()[i] || {}).nom; garderScroll(); }, _bkQuand: (k, v) => { X[k] = v; }, _rdOuv: (v, f) => { X.rdOuv = v; if (f) { garderScroll(); const c = $('exRdNom'); if (c) c.focus(); } }, roleSemaine, roleLibre, bkAdd, bkDel, bkAjout, _bkOuv: v => { X.bkOuv = v; }, version: v => { X.etatVersion = v; rendreCorps(); },
  etatVue: k => { X.etatVue = k; X.etatFiltre = ''; rendreCorps(); }, etatFiltre: v => { X.etatFiltre = v; rendreCorps(); },
  prm, calculer, abandonProp, pDrag, pDrop, dispoOuv, dType, dRang, dRangAdd, dRangDel, appliquerModele, ttBascule, ttFiltre, absBascule, absFiltre, etuMenu, edtReinit, grDrop, siegeMenu, edtChoix, edtAbsJour, edtAbsRet, edtReinitSalle, planMode: v => { X.planMode = v; rendreCorps(); }, pcClasse: i => { X.pcClasse = pcClasses()[i]; X.pcRefK = null; garderScroll(); }, pcSrc: v => { srcPlan(v); if (X.ecriture) modifie(); X.pcRefK = null; garderScroll(); }, pcRef: v => { X.pcRefK = v; }, pcJour: j => { X.pcJour = j; garderScroll(); }, pcOpt: (k, v, re) => { X[k] = v; if (re) garderScroll(); }, burRegle, burVoir, burFait: () => { const Q = burSuivi(); if (Q) burMarquer(Q.L, Q.alpha, Q.sem, Q.jour); }, burPdf, burTest, burPose, pcRetablir, pcMemePlaces, pcPdf, pcEtiquettes, _nr: v => { X.nrFerme = v; }, demiVue: v => { X.demiVue = v; garderScroll(); }, vueEmarg: v => { X.vueEmarg = v; garderScroll(); }, cmpBascule, cmpVider, gSurvAdd, gSurvDel, gSurvTous, gSurvRemp, gSurvCren, pdfEmargEpreuves, dDeskAdd, dDeskDel, profDrag, profDrop, profPlace, basculerProp, figer, deplacerGroupe, appliquer, retirerOptim, voirPlan, exportExcel, pdfEtat, pdfPlans, pdfRepartition, pdfEmargement };
})();
