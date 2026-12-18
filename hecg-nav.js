/* Menu principal unifié du CRM HECG — même navigation sur toutes les pages du personnel.
   Remplace le bloc de liens du premier <nav> de la page (le reste du <nav> — nom, déconnexion — est conservé).
   Les identifiants historiques (navVieScolaire, navHistorique, navParametres, navPilotage, navTrophees,
   navTropheesBadge) sont conservés : les scripts des pages qui les manipulent continuent de fonctionner. */
(function () {
  var MAITRES_PILOTAGE = ['m.mokhtari@hecg.fr', 'a.mhoudini@hecg.fr'];
  var ITEMS = [
    { href: 'dashboard.html',    label: 'Étudiants',    match: ['dashboard', 'dossier'] },
    { href: 'partenaires.html',  label: 'Entreprises',  match: ['partenaires', 'dossier_partenaire', 'prospects'] },
    { href: 'alertes.html',      label: 'Alertes',      match: ['alertes'] },
    { href: 'offres.html',       label: 'Offres',       match: ['offres'] },
    { href: 'statistiques.html', label: 'Statistiques', match: ['statistiques'] },
    { href: 'campagnes.html',    label: 'Communication', match: ['campagnes', 'campagne', 'communication'] },
    { href: 'missions.html',     label: 'Tâches',       match: ['missions'] },
    { href: 'vie_scolaire.html', label: 'Vie scolaire', match: ['vie_scolaire'], id: 'navVieScolaire', si: function (u) { return !!u.vieScRole; } },
    { href: 'pilotage.html',     label: 'Pilotage Workspace', match: ['pilotage'], id: 'navPilotage', si: function (u) { return MAITRES_PILOTAGE.indexOf(String(u.email || '').toLowerCase()) !== -1; } },
    { href: 'historique.html',   label: 'Historique',   match: ['historique'], id: 'navHistorique', si: function (u) { return u.role === 'Administrateur'; } },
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

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', construire);
  else construire();
})();
