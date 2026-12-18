/* Menu principal unifié du CRM HECG — même navigation sur toutes les pages du personnel.
   Remplace le bloc de liens du premier <nav> de la page (le reste du <nav> — nom, déconnexion — est conservé).
   Les identifiants historiques (navVieScolaire, navHistorique, navParametres, navPilotage, navTrophees,
   navTropheesBadge) sont conservés : les scripts des pages qui les manipulent continuent de fonctionner. */
(function () {
  var MAITRES_PILOTAGE = ['m.mokhtari@hecg.fr', 'a.mhoudini@hecg.fr'];
  var ITEMS = [
    { href: 'dashboard.html',    label: 'Étudiants',    match: ['dashboard', 'dossier'], mod: 'etudiants' },
    { href: 'partenaires.html',  label: 'Entreprises',  match: ['partenaires', 'dossier_partenaire', 'prospects'], mod: 'entreprises' },
    { href: 'alertes.html',      label: 'Alertes',      match: ['alertes'], mod: 'alertes' },
    { href: 'offres.html',       label: 'Offres',       match: ['offres'], mod: 'offres' },
    { href: 'statistiques.html', label: 'Statistiques', match: ['statistiques'], mod: 'statistiques' },
    { href: 'campagnes.html',    label: 'Communication', match: ['campagnes', 'campagne', 'communication'], mod: 'communication' },
    { href: 'missions.html',     label: 'Tâches',       match: ['missions'], mod: 'taches' },
    { href: 'cv.html',           label: 'CV',           match: ['cv'], mod: 'cv' },
    { href: 'vie_scolaire.html', label: 'Vie scolaire', match: ['vie_scolaire'], mod: 'vie_scolaire', id: 'navVieScolaire', si: function (u) { return !!u.vieScRole; } },
    { href: 'pilotage.html',     label: 'Pilotage Workspace', match: ['pilotage'], mod: 'pilotage', id: 'navPilotage', si: function (u) { return MAITRES_PILOTAGE.indexOf(String(u.email || '').toLowerCase()) !== -1; } },
    { href: 'historique.html',   label: 'Historique',   match: ['historique'], mod: 'historique', id: 'navHistorique', si: function (u) { return u.role === 'Administrateur'; } },
    { href: 'parametres.html',   label: 'Paramètres',   match: ['parametres'], id: 'navParametres', si: function (u) { return String(u.email || '').toLowerCase() === 'm.mokhtari@hecg.fr'; } },
    { href: 'trophees.html',     label: 'Trophées',     match: ['trophees'], id: 'navTrophees', si: function (u) { return !!u.email; }, badge: true }
  ];

  function css() {
    if (document.getElementById('hecgNavCss')) return;
    var st = document.createElement('style');
    st.id = 'hecgNavCss';
    st.textContent =
      '.hecg-nav{display:flex;align-items:center;gap:2px;overflow-x:auto;scrollbar-width:none;border-left:1px solid #e5e7eb;padding-left:14px;margin-left:6px}' +
      '.hecg-nav::-webkit-scrollbar{display:none}' +
      '.hecg-nav a{position:relative;white-space:nowrap;font:600 13px/1 system-ui,-apple-system,"Segoe UI",Roboto,sans-serif;color:#64748b;padding:8px 11px;border-radius:9px;text-decoration:none;transition:background .15s,color .15s}' +
      '.hecg-nav a:hover{color:#1A4E8A;background:#f1f5f9}' +
      '.hecg-nav a.actif{color:#1A4E8A;background:#e8eef7;font-weight:700}' +
      '.hecg-nav a.hecg-hidden{display:none}' +
      '.hecg-nav .hecg-dot{position:absolute;top:5px;right:4px;width:7px;height:7px;border-radius:50%;background:#ef4444}';
    (document.head || document.documentElement).appendChild(st);
  }

  function pageCourante() {
    var f = (location.pathname.split('/').pop() || 'dashboard.html').replace(/\.html?$/i, '').toLowerCase();
    return decodeURIComponent(f);
  }

  function construire() {
    var u = {};
    try { u = JSON.parse(localStorage.getItem('user') || '{}') || {}; } catch (e) {}
    if (!u || !u.role || u.role === 'Etudiant') return; // espace étudiant : menu propre à la page
    var nav = document.querySelector('nav');
    if (!nav || nav.getAttribute('data-hecg-nav') === '1') return;
    // Conteneur de liens = l'élément du <nav> qui contient le plus de liens vers des pages .html
    var best = null, bestN = 0;
    nav.querySelectorAll('div').forEach(function (d) {
      var n = 0;
      for (var i = 0; i < d.children.length; i++) { var c = d.children[i]; if (c.tagName === 'A' && /\.html/.test(c.getAttribute('href') || '')) n++; }
      if (n > bestN) { best = d; bestN = n; }
    });
    css();
    var cible = best;
    if (!cible) { // pas de bloc de liens : on l'insère après le logo
      cible = document.createElement('div');
      var first = nav.firstElementChild;
      if (first) first.appendChild(cible); else nav.appendChild(cible);
    }
    var page = pageCourante();
    var html = ITEMS.map(function (it) {
      var visible = !it.si || it.si(u);
      var actif = it.match.indexOf(page) !== -1;
      return '<a href="' + it.href + '"' + (it.id ? ' id="' + it.id + '"' : '') +
        ' class="' + (actif ? 'actif' : '') + (visible ? '' : ' hecg-hidden') + '">' + it.label +
        (it.badge ? '<span id="navTropheesBadge" class="hecg-dot" style="display:' + (localStorage.getItem('hecg_trophees_new') ? 'inline-block' : 'none') + '"></span>' : '') + '</a>';
    }).join('');
    cible.className = 'hecg-nav';
    cible.removeAttribute('style');
    cible.innerHTML = html;
    nav.setAttribute('data-hecg-nav', '1');
    // Les pages retirent « hidden » sur ces liens : on neutralise la classe Tailwind (on gère la visibilité ici)
  }

  // ── Console des droits (Paramètres) : modules interdits masqués, lecture seule signalée ──
  var API = 'https://script.google.com/macros/s/AKfycbwfwxfVa2968AgKLdwwV8VIazVACVPVypKXrEUTc-zTuQ08gda8m5_qPfC2BgMyJMwb/exec';
  var PAGE_MOD = { dashboard: 'etudiants', dossier: 'etudiants', partenaires: 'entreprises', dossier_partenaire: 'entreprises', prospects: 'entreprises',
    alertes: 'alertes', offres: 'offres', statistiques: 'statistiques', campagnes: 'communication.campagnes', campagne: 'communication.campagnes',
    communication: 'communication.posts', missions: 'taches', vie_scolaire: 'vie_scolaire', pilotage: 'pilotage', historique: 'historique', positionnement: 'vs.fp2', cv: 'cv' };
  function parent(m) { return m.indexOf('vs.') === 0 ? 'vie_scolaire' : (m.indexOf('.') > 0 ? m.split('.')[0] : ''); }
  function niveau(d, m) { if (!m) return ''; return d[m] || (parent(m) && d[parent(m)]) || ''; }
  function appliquerDroits(d) {
    window.HECG_DROITS = d || {};
    var page = pageCourante();
    ITEMS.forEach(function (it) {
      if (!it.mod) return;
      var n = niveau(d, it.mod);
      // Communication : masquée seulement si ses deux écrans sont interdits
      if (it.mod === 'communication' && !d.communication) n = (niveau(d, 'communication.campagnes') === 'aucun' && niveau(d, 'communication.posts') === 'aucun') ? 'aucun' : '';
      if (n !== 'aucun') return;
      document.querySelectorAll('.hecg-nav a[href="' + it.href + '"]').forEach(function (a) { a.classList.add('hecg-hidden'); });
    });
    // Vie scolaire : boutons des sous-modules interdits
    Object.keys(d).forEach(function (m) {
      if (m.indexOf('vs.') !== 0 || d[m] !== 'aucun') return;
      var b = document.getElementById('nav-' + m.slice(3)); if (b) { b.classList.add('hidden'); b.style.display = 'none'; }
    });
    if (niveau(d, 'vie_scolaire') === 'aucun') document.querySelectorAll('[id^="nav-"]').forEach(function (b) { if (b.classList.contains('nav-btn')) { b.classList.add('hidden'); b.style.display = 'none'; } });
    if (typeof window.vsMajAvance === 'function') try { window.vsMajAvance(); } catch (e) {}
    var nPage = niveau(d, PAGE_MOD[page]);
    if (nPage === 'aucun') {
      var o = document.createElement('div');
      o.style.cssText = 'position:fixed;inset:0;top:72px;background:#f8fafc;z-index:40;display:flex;align-items:center;justify-content:center;font:600 15px system-ui;color:#475569;text-align:center;padding:24px';
      o.innerHTML = '<div><div style="font-size:20px;font-weight:800;color:#1A4E8A;margin-bottom:6px">Accès non autorisé</div>Ce module ne fait pas partie de vos accès. Contactez m.mokhtari@hecg.fr si besoin.</div>';
      document.body.appendChild(o);
    } else if (nPage === 'lecture' && !document.getElementById('hecgLectureSeule')) {
      var b = document.createElement('div');
      b.id = 'hecgLectureSeule';
      b.style.cssText = 'background:#fef3c7;color:#92400e;font:600 12px system-ui;text-align:center;padding:7px 12px;border-bottom:1px solid #fde68a';
      b.textContent = 'Accès en lecture seule : vous pouvez consulter ce module mais pas le modifier.';
      var nav = document.querySelector('nav'); if (nav && nav.parentNode) nav.parentNode.insertBefore(b, nav.nextSibling);
    }
  }
  function chargerDroits() {
    var u = {};
    try { u = JSON.parse(localStorage.getItem('user') || '{}') || {}; } catch (e) {}
    if (!u.sessionToken || !u.role || u.role === 'Etudiant') return;
    var cle = 'hecg_droits_' + String(u.sessionToken).slice(-12);
    var c = null;
    try { c = JSON.parse(sessionStorage.getItem(cle) || 'null'); } catch (e) {}
    if (c && Date.now() - c.t < 10 * 60 * 1000) { appliquerDroits(c.d); return; }
    fetch(API, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ action: 'getMesDroits', sessionToken: u.sessionToken }) })
      .then(function (r) { return r.json(); })
      .then(function (r) { if (!r || !r.success) return; try { sessionStorage.setItem(cle, JSON.stringify({ t: Date.now(), d: r.droits || {} })); } catch (e) {} appliquerDroits(r.droits || {}); })
      .catch(function () {});
  }

  function demarrer() { construire(); chargerDroits(); }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', demarrer);
  else demarrer();
})();
