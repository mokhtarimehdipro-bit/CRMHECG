/* Menu principal unifié du CRM HECG — même navigation sur toutes les pages du personnel.
   Remplace le bloc de liens du premier <nav> de la page (le reste du <nav> — nom, déconnexion — est conservé).
   Les identifiants historiques (navVieScolaire, navHistorique, navParametres, navPilotage, navTrophees,
   navTropheesBadge) sont conservés : les scripts des pages qui les manipulent continuent de fonctionner. */
(function () {
  var MAITRES_PILOTAGE = ['m.mokhtari@hecg.fr', 'a.mhoudini@hecg.fr'];
  // Accès « Objectifs » et saisies du pilotage (réglages du tableau de pilotage), mémorisés pour l'affichage ; le serveur contrôle toujours
  function ouvert(u) { try { var o = JSON.parse(localStorage.getItem('hecg_inde') || '{}'); return o.m === u.email ? o : {}; } catch (e) { return {}; } }
  var ITEMS = [
    { href: 'dashboard.html',    label: 'Étudiants',    match: ['dashboard', 'dossier'], mod: 'etudiants' },
    { href: 'partenaires.html',  label: 'Entreprises',  match: ['partenaires', 'dossier_partenaire', 'prospects'], mod: 'entreprises' },
    { href: 'lycees.html',       label: 'Lycées',       match: ['lycees'], id: 'navLycees', si: function (u) { return String(u.email || '').toLowerCase() === 'm.mokhtari@hecg.fr' || ouvert(u).lyc; } },
    { href: 'alertes.html',      label: 'Alertes',      match: ['alertes'], mod: 'alertes' },
    { href: 'offres.html',       label: 'Offres',       match: ['offres'], mod: 'offres' },
    { href: 'statistiques.html', label: 'Statistiques', match: ['statistiques'], mod: 'statistiques' },
    { href: 'campagnes.html',    label: 'Communication', match: ['campagnes', 'campagne', 'communication'], mod: 'communication' },
    { href: 'missions.html',     label: 'Tâches',       match: ['missions'], mod: 'taches' },
    { href: 'objectifs.html',   label: 'Objectifs',    match: ['objectifs'], id: 'navObjectifs', si: function (u) { return !!ouvert(u).obj; } },
    { href: 'cv.html',           label: 'CV',           match: ['cv'], mod: 'cv' },
    { href: 'vie_scolaire.html', label: 'Vie scolaire', match: ['vie_scolaire'], mod: 'vie_scolaire', id: 'navVieScolaire', si: function (u) { return !!u.vieScRole; } },
    { href: 'tableau_pilotage.html', label: 'Tableau de pilotage', match: ['tableau_pilotage'], id: 'navTableauPilotage', si: function (u) { return String(u.email || '').toLowerCase() === 'm.mokhtari@hecg.fr' || !!ouvert(u).dir; } },
    { href: 'pilotage.html',     label: 'Pilotage Workspace', match: ['pilotage'], mod: 'pilotage', id: 'navPilotage', si: function (u) { return MAITRES_PILOTAGE.indexOf(String(u.email || '').toLowerCase()) !== -1; } },
    { href: 'historique.html',   label: 'Historique',   match: ['historique'], mod: 'historique', id: 'navHistorique', si: function (u) { return u.role === 'Administrateur'; } },
    { href: 'parametres.html',   label: 'Paramètres',   match: ['parametres'], id: 'navParametres', si: function (u) { return String(u.email || '').toLowerCase() === 'm.mokhtari@hecg.fr'; } },
    { href: 'trophees.html',     label: 'Trophées',     match: ['trophees'], id: 'navTrophees', si: function (u) { return !!u.email; }, badge: true },
    { href: 'guide.html',        label: 'Guides',       match: ['guide'] }
  ];

  // Nouvelle présentation (hecg-da.js) : colonne latérale, liens groupés par métier
  var GROUPES = [['Suivi', ['dashboard', 'vie_scolaire', 'missions', 'alertes', 'objectifs']], ['Développement', ['partenaires', 'lycees', 'offres', 'cv', 'campagnes']],
    ['Direction', ['tableau_pilotage', 'statistiques', 'historique', 'pilotage', 'parametres']], ['Équipe', ['trophees', 'guide']]];
  var ICONES = { dashboard: 'graduation-cap', vie_scolaire: 'school', missions: 'list-checks', alertes: 'bell', objectifs: 'target', partenaires: 'building-2', lycees: 'library', offres: 'briefcase', cv: 'file-user', campagnes: 'megaphone',
    tableau_pilotage: 'gauge', statistiques: 'chart-column', historique: 'history', pilotage: 'cloud-cog', parametres: 'sliders-horizontal', trophees: 'trophy', guide: 'life-buoy' };
  function da() { return window.HECG_DA && window.HECG_DA.actif; }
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
      return '<a href="' + it.href + '"' + (da() ? ' title="' + it.label + '"' : '') + (it.id ? ' id="' + it.id + '"' : '') +
        ' class="' + (actif ? 'actif' : '') + (visible ? '' : ' hecg-hidden') + '">' + (da() ? HECG_DA.icone(ICONES[it.href.replace('.html', '')]) + '<span>' + it.label + '</span>' : it.label) +
        (it.badge ? '<span id="navTropheesBadge" class="hecg-dot" style="display:' + (localStorage.getItem('hecg_trophees_new') ? 'inline-block' : 'none') + '"></span>' : '') + '</a>';
    });
    if (da()) html = GROUPES.map(function (g) { return '<div class="da-g"><p>' + g[0] + '</p>' + g[1].map(function (k) { return html[ITEMS.findIndex(function (i) { return i.href === k + '.html'; })] || ''; }).join('') + '</div>'; });
    html = html.join('');
    cible.className = 'hecg-nav';
    cible.removeAttribute('style');
    cible.innerHTML = html;
    nav.setAttribute('data-hecg-nav', '1');
    if (da()) { pied(nav, u); var mob = document.createElement('a'); mob.href = '#'; mob.className = 'da-mob'; mob.textContent = 'Ancienne présentation'; mob.onclick = function (e) { e.preventDefault(); HECG_DA.basculer(false); }; cible.appendChild(mob); }
    else if (window.HECG_DA && HECG_DA.droit) { var essai = document.createElement('button'); essai.textContent = 'Nouvelle présentation'; essai.style.cssText = 'flex-shrink:0;margin-left:12px;font:600 12px system-ui;color:#1A4E8A;border:1px solid #cbd5e1;border-radius:8px;padding:6px 10px;background:#fff'; essai.onclick = function () { HECG_DA.basculer(true); }; nav.insertBefore(essai, nav.children[1] || null); }
    // Les pages retirent « hidden » sur ces liens : on neutralise la classe Tailwind (on gère la visibilité ici)
  }

  function pied(nav, u) {
    var h = document.documentElement, d = document.createElement('div'); d.className = 'da-pied';
    var b = function (cl, ic, t) { return '<button type="button" class="' + cl + '" title="' + t + '">' + HECG_DA.icone(ic) + '<span>' + t + '</span></button>'; };
    d.innerHTML = '<div class="da-nom"></div>' + b('da-ia', 'bot', 'Assistant IA') + b('da-reduire', 'panel-left-close', 'Réduire le menu') + b('da-ancien', 'history', 'Ancienne présentation') + b('da-sortie', 'log-out', 'Déconnexion');
    d.querySelector('.da-nom').textContent = u.nom || u.email || '';
    d.querySelector('.da-ia').onclick = function () { var a = document.getElementById('hecgAssistBtn'); if (a) a.click(); };
    var lib = function () { var r = h.hasAttribute('data-da-rail'), t = r ? 'Agrandir le menu' : 'Réduire le menu', e = d.querySelector('.da-reduire'); e.title = t; e.lastChild.textContent = t; };
    d.querySelector('.da-reduire').onclick = function () { var r = !h.hasAttribute('data-da-rail'); h.toggleAttribute('data-da-rail', r); localStorage.setItem('hecg_da_rail', r ? '1' : '0'); lib(); window.dispatchEvent(new Event('resize')); };
    d.querySelector('.da-ancien').onclick = function () { HECG_DA.basculer(false); };
    d.querySelector('.da-sortie').onclick = function () { localStorage.clear(); location.href = 'index.html'; };
    nav.appendChild(d); lib(); h.setAttribute('data-da-nav', '');
  }

  // ── Console des droits (Paramètres) : modules interdits masqués, lecture seule signalée ──
  var API = 'https://script.google.com/macros/s/AKfycbwfwxfVa2968AgKLdwwV8VIazVACVPVypKXrEUTc-zTuQ08gda8m5_qPfC2BgMyJMwb/exec';
  var PAGE_MOD = { dashboard: 'etudiants', dossier: 'etudiants', partenaires: 'entreprises', dossier_partenaire: 'entreprises', prospects: 'entreprises',
    alertes: 'alertes', offres: 'offres', statistiques: 'statistiques', campagnes: 'communication.campagnes', campagne: 'communication.campagnes',
    communication: 'communication.posts', missions: 'taches', vie_scolaire: 'vie_scolaire', pilotage: 'pilotage', historique: 'historique', positionnement: 'vs.fp2', cv: 'cv' };
  function parent(m) { return m.indexOf('vs.') === 0 ? 'vie_scolaire' : (m.indexOf('.') > 0 ? m.split('.')[0] : ''); }
  function niveau(d, m) { if (!m) return ''; return d[m] || (parent(m) && d[parent(m)]) || ''; }
  function appliquerInde(u, i) {
    if (!i) return;
    try { localStorage.setItem('hecg_inde', JSON.stringify({ m: u.email, obj: !!i.obj, saisie: !!i.saisie, lyc: !!i.lyc, dir: !!i.dir })); } catch (e) {}
    ITEMS.forEach(function (it) { if (it.id !== 'navObjectifs' && it.id !== 'navLycees' && it.id !== 'navTableauPilotage') return; var a = document.getElementById(it.id); if (a) a.classList.toggle('hecg-hidden', !it.si(u)); });
  }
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
    var cle = 'hecg_droits3_' + String(u.sessionToken).slice(-12);
    var c = null;
    try { c = JSON.parse(sessionStorage.getItem(cle) || 'null'); } catch (e) {}
    if (c && Date.now() - c.t < 10 * 60 * 1000) { appliquerInde(u, c.i); appliquerDroits(c.d); return; }
    fetch(API, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ action: 'getMesDroits', sessionToken: u.sessionToken }) })
      .then(function (r) { return r.json(); })
      .then(function (r) { if (!r || !r.success) return; try { sessionStorage.setItem(cle, JSON.stringify({ t: Date.now(), d: r.droits || {}, i: r.inde })); } catch (e) {} appliquerInde(u, r.inde); appliquerDroits(r.droits || {}); })
      .catch(function () {});
  }

  function demarrer() { construire(); chargerDroits(); }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', demarrer);
  else demarrer();
})();

/* ── Assistant IA (assistant.gs) : bulle en bas à gauche sur toutes les pages de l'équipe ── */
(function () {
  var API = 'https://script.google.com/macros/s/AKfycbwfwxfVa2968AgKLdwwV8VIazVACVPVypKXrEUTc-zTuQ08gda8m5_qPfC2BgMyJMwb/exec';
  var u = {};
  try { u = JSON.parse(localStorage.getItem('user') || '{}') || {}; } catch (e) {}
  if (!u.sessionToken || !u.role || u.role === 'Etudiant') return;
  var CLE = 'hecg_assistant_conv';
  var conv = { messages: [], affichage: [] };
  try { conv = JSON.parse(sessionStorage.getItem(CLE) || 'null') || conv; } catch (e) {}
  function sauver() { try { sessionStorage.setItem(CLE, JSON.stringify(conv)); } catch (e) { conv.messages = []; } }
  function esc(s) { return String(s || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
  function md(t) {
    return esc(t).replace(/\*\*(.+?)\*\*/g, '<b>$1</b>').replace(/`([^`]+)`/g, '<code>$1</code>')
      .replace(/^#{1,4} (.+)$/gm, '<b>$1</b>').replace(/^[-•] (.+)$/gm, '<div style="padding-left:12px">• $1</div>')
      .replace(/\n/g, '<br>').replace(/<\/div><br>/g, '</div>');
  }
  function appel(corps) {
    return fetch(API, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify(Object.assign({ action: 'assistant', sessionToken: u.sessionToken }, corps)) })
      .then(function (r) { return r.text(); })
      .then(function (t) { try { return JSON.parse(t); } catch (e) { var m = (t.match(/<div[^>]*>([^<]{5,300})<\/div>/) || [])[1] || t.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 200); throw new Error('Réponse inattendue du serveur : ' + m); } });
  }
  function monter() {
    if (document.getElementById('hecgAssistBtn') || window.HECG_DROITS && window.HECG_DROITS.assistant === 'aucun') return;
    var st = document.createElement('style');
    st.textContent = '#hecgAssistBtn{position:fixed;left:76px;bottom:22px;z-index:9990;background:#1A4E8A;color:#fff;border:0;border-radius:999px;padding:10px 16px;font:700 13px system-ui;box-shadow:0 6px 20px rgba(26,78,138,.35);cursor:pointer}'
      + '#hecgAssistBtn:hover{background:#163f70}#hecgAssist{position:fixed;left:76px;bottom:72px;z-index:9991;width:390px;max-width:calc(100vw - 94px);height:560px;max-height:calc(100vh - 100px);background:#fff;border-radius:16px;box-shadow:0 18px 50px rgba(15,23,42,.28);display:none;flex-direction:column;overflow:hidden;font:14px system-ui;color:#1e293b}'
      + '#hecgAssist .ha-tete{background:#1A4E8A;color:#fff;padding:11px 14px;display:flex;align-items:center;gap:8px}#hecgAssist .ha-tete b{flex:1}#hecgAssist .ha-tete button{background:rgba(255,255,255,.15);border:0;color:#fff;border-radius:8px;padding:4px 9px;font:600 11px system-ui;cursor:pointer}'
      + '#hecgAssist .ha-fil{flex:1;overflow:auto;padding:12px;background:#f8fafc}#hecgAssist .ha-m{max-width:88%;margin:0 0 9px;padding:8px 11px;border-radius:12px;line-height:1.45;word-wrap:break-word}'
      + '#hecgAssist .ha-u{margin-left:auto;background:#1A4E8A;color:#fff;border-bottom-right-radius:4px}#hecgAssist .ha-a{background:#fff;border:1px solid #e2e8f0;border-bottom-left-radius:4px}#hecgAssist .ha-err{background:#fef2f2;border:1px solid #fecaca;color:#991b1b}'
      + '#hecgAssist .ha-pied{border-top:1px solid #e2e8f0;padding:8px;display:flex;gap:6px}#hecgAssist textarea{flex:1;resize:none;border:1px solid #cbd5e1;border-radius:10px;padding:7px 9px;font:14px system-ui;height:40px}'
      + '#hecgAssist .ha-env{background:#F26522;color:#fff;border:0;border-radius:10px;padding:0 14px;font-weight:700;cursor:pointer}#hecgAssist .ha-env:disabled{opacity:.5}#hecgAssist .ha-quota{font-size:11px;color:#64748b;padding:0 12px 6px}';
    document.head.appendChild(st);
    var b = document.createElement('button'); b.id = 'hecgAssistBtn'; b.textContent = 'Assistant IA'; b.onclick = basculer;
    var p = document.createElement('div'); p.id = 'hecgAssist';
    p.innerHTML = '<div class="ha-tete"><b>Assistant IA du CRM</b><button id="haNouv" title="Effacer la conversation">Nouvelle</button><button id="haFerm">Fermer</button></div>'
      + '<div class="ha-fil" id="haFil"></div><div class="ha-pied"><textarea id="haTxt" placeholder="Ex. : quels étudiants de BTS CG 1 Aix sont sans alternance ?"></textarea><button class="ha-env" id="haEnv">Envoyer</button></div><div class="ha-quota" id="haQuota"></div>';
    document.body.appendChild(b); document.body.appendChild(p);
    document.getElementById('haFerm').onclick = basculer;
    document.getElementById('haNouv').onclick = function () { conv = { messages: [], affichage: [] }; sauver(); rendre(); };
    document.getElementById('haEnv').onclick = envoyer;
    document.getElementById('haTxt').onkeydown = function (e) { if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); envoyer(); } };
  }
  var etatCharge = false;
  function basculer() {
    var p = document.getElementById('hecgAssist'), ouvert = p.style.display === 'flex';
    p.style.display = ouvert ? 'none' : 'flex';
    if (!ouvert) { rendre(); document.getElementById('haTxt').focus(); if (!etatCharge) { etatCharge = true; appel({ op: 'etat' }).then(majQuota).catch(function () {}); } }
  }
  var EQUIPE = null;
  function majQuota(r) {
    if (!r || !r.success) return;
    var el = document.getElementById('haQuota');
    if (r.actif === false) { el.textContent = 'Mode gratuit : navigation, exports, comptages et activité de l\'équipe (tapez « aide »). Tout est tracé dans l\'Historique.'; return; }
    if (r.equipe) EQUIPE = r.equipe;
    if (!EQUIPE) { el.textContent = 'Tout est tracé dans l\'Historique.'; return; }   // jetons : visibles du compte maître seulement
    var t = 'Vous ce mois : ' + Math.round((r.utilises || 0) / 1000) + ' k / ' + Math.round((r.quota || 0) / 1000) + ' k jetons';
    if (EQUIPE) { var e = EQUIPE, k = function (n) { return n >= 1e6 ? (Math.round(n / 1e5) / 10) + ' M' : Math.round(n / 1000) + ' k'; };
      t += ' · Équipe (' + (({ gemini: 'Gemini', mistral: 'Mistral' })[e.four] || 'Claude') + ') aujourd\'hui : ' + e.jour.appels + (e.limiteJour ? ' / ' + e.limiteJour : '') + ' requêtes, ' + k(e.jour.jetons) + ' jetons · ce mois : ' + k(e.mois.jetons) + ' jetons'; }
    el.textContent = t + ' · tout est tracé dans l\'Historique';
  }
  function rendre(enCours) {
    var f = document.getElementById('haFil'); if (!f) return;
    var h = conv.affichage.length ? '' : '<div class="ha-m ha-a">Bonjour ' + esc((u.nom || '').split(' ')[0]) + ' ! Demandez-moi par exemple « amène-moi sur le dossier du partenaire Cabinet Clere », « exporte les DSCG d\'Aix et de Marseille », « combien d\'inscrits sans alternance ? » ou « qui a été le plus actif cette semaine ? ». Tapez « aide » pour la liste.</div>';
    conv.affichage.forEach(function (m) {
      if (m.r === 'l') { h += '<div class="ha-m ha-a">' + (m.liens || []).map(function (l) { return '<a href="' + esc(l.url) + '" style="display:block;margin:3px 0;background:#1A4E8A;color:#fff;border-radius:8px;padding:6px 11px;font-weight:700;text-decoration:none">' + (l.type ? '<span style="opacity:.75;font-weight:600">' + esc(l.type) + ' · </span>' : '') + esc(l.nom) + '</a>'; }).join('') + '</div>'; return; }
      if (m.r === 'f') { h += '<div class="ha-m ha-a"><button data-f="' + esc(m.t) + '" onclick="hecgAssistDl(this.dataset.f)" style="background:#F26522;color:#fff;border:0;border-radius:8px;padding:6px 11px;font-weight:700;cursor:pointer">Télécharger ' + esc(m.t) + '</button><div style="font-size:11px;color:#64748b;margin-top:4px">' + (m.n || 0) + ' ligne(s) — s\'ouvre dans Excel</div></div>'; return; }
      h += '<div class="ha-m ' + (m.r === 'u' ? 'ha-u">' + esc(m.t).replace(/\n/g, '<br>') : (m.r === 'e' ? 'ha-err">' : 'ha-a">') + md(m.t)) + '</div>'; });
    if (enCours) h += '<div class="ha-m ha-a" style="color:#64748b">Recherche en cours…</div>';
    f.innerHTML = h; f.scrollTop = f.scrollHeight;
  }
  var FICH = {};
  // Questions sur l'utilisation de l'application : réponse tirée des guides (guides.js), sans serveur ni IA
  var VIDES = /^(comment|ou|est|sont|ce|que|qui|quoi|les|le|la|l|des|de|du|d|un|une|en|au|aux|a|pour|sur|dans|et|je|on|j|peux|peut|puis|faire|fait|faut|il|y|se|me|mon|ma|mes|nous|vous|tu|trouver|trouve|sert|servent|pourquoi|quel|quelle|quels|quelles|avec|par|pas|ne|n|c|s|qu|t|cela|ca|ceci)$/;
  function nrm(t) { return String(t || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim(); }
  function chercherGuides(q) {
    var G = window.HECG_GUIDES || []; if (!G.length) return null;
    var entiers = nrm(q).split(' ').filter(function (w) { return w.length > 1 && !VIDES.test(w); });
    var mots = entiers.map(function (w) { return w.slice(0, Math.min(w.length, 6)); });
    if (!mots.length) return null;
    var res = [];
    G.forEach(function (g) {
      var tg = nrm(g.titre + ' ' + (g.resume || ''));
      (g.sections || []).forEach(function (sec) {
        (sec.p || []).concat(sec.l || []).forEach(function (txt) {
          var tt = ' ' + nrm(txt) + ' ', ctx = ' ' + nrm(sec.t) + ' ' + tg + ' ', sc = 0;
          mots.forEach(function (w, i) { if (tt.indexOf(' ' + entiers[i] + ' ') !== -1) sc += 3; else if (tt.indexOf(' ' + w) !== -1) sc += 2; else if (ctx.indexOf(' ' + w) !== -1) sc += 1; });
          if (sc >= Math.max(2, mots.length)) res.push({ sc: sc, g: g, t: txt });
        });
      });
    });
    if (!res.length) return null;
    res.sort(function (a, b) { return b.sc - a.sc; });
    var top = res.filter(function (r) { return r.sc >= res[0].sc - 1; }).slice(0, 3), vus = {}, liens = [];
    top.forEach(function (r) { if (!vus[r.g.id]) { vus[r.g.id] = 1; liens.push({ url: 'guide.html#' + r.g.id, nom: 'Guide « ' + r.g.titre + ' »', type: 'Guide' }); if (r.g.page && !vus[r.g.page]) { vus[r.g.page] = 1; liens.push({ url: r.g.page, nom: 'Ouvrir la page ' + r.g.titre }); } } });
    return { texte: 'D\'après les guides de l\'application :\n' + top.map(function (r) { return '- **' + r.g.titre + '** : ' + r.t; }).join('\n'), liens: liens.slice(0, 4) };
  }
  window.hecgAssistDl = function (nom) {
    var csv = FICH[nom]; if (!csv) { alert("Fichier expiré : redemandez l'export à l'assistant."); return; }
    var a = document.createElement('a'); a.href = URL.createObjectURL(new Blob(['\ufeff' + csv], { type: 'text/csv;charset=utf-8' })); a.download = nom; document.body.appendChild(a); a.click(); a.remove();
  };
  function envoyer() {
    var t = document.getElementById('haTxt'), btn = document.getElementById('haEnv'), q = t.value.trim();
    if (!q || btn.disabled) return;
    t.value = ''; btn.disabled = true;
    conv.affichage.push({ r: 'u', t: q }); rendre(true);
    var prec = conv.derniere || '';
    appel({ op: 'question', texte: q, messages: conv.messages, derniereQuestion: prec }).then(function (r) {
      if (r.success && r.incompris) { var gd = chercherGuides(q); if (gd) { r.texte = gd.texte; r.liens = gd.liens; r.aller = false; } }
      if (r.success) { conv.derniere = q; conv.messages = r.messages || []; conv.affichage.push({ r: 'a', t: r.texte }); (r.fichiers || []).forEach(function (f) { FICH[f.nom] = f.csv; conv.affichage.push({ r: 'f', t: f.nom, n: f.lignes }); }); if ((r.liens || []).length) { conv.affichage.push({ r: 'l', liens: r.liens }); if (r.aller && r.liens.length === 1) { var dest = r.liens[0].url; setTimeout(function () { sauver(); location.href = dest; }, 900); } } majQuota({ success: true, utilises: r.utilises, quota: r.quota, actif: r.actif, equipe: r.equipe }); }
      else conv.affichage.push({ r: 'e', t: r.message || 'Erreur' });
    }).catch(function (e) { conv.affichage.push({ r: 'e', t: (e && /Réponse inattendue/.test(e.message)) ? e.message : 'Connexion au serveur impossible (' + ((e && e.message) || 'réseau') + ').' }); })
      .then(function () { btn.disabled = false; sauver(); rendre(); });
  }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', function () { setTimeout(monter, 300); });
  else setTimeout(monter, 300);
})();

/* ── Nouveautés (nouveautes.js) : affichées une fois à chaque membre après une mise à jour ── */
(function () {
  var API = 'https://script.google.com/macros/s/AKfycbwfwxfVa2968AgKLdwwV8VIazVACVPVypKXrEUTc-zTuQ08gda8m5_qPfC2BgMyJMwb/exec';
  var u = {};
  try { u = JSON.parse(localStorage.getItem('user') || '{}') || {}; } catch (e) {}
  if (!u.sessionToken || !u.role || u.role === 'Etudiant') return;
  var CLE = 'hecg_nouv_vu_' + (u.ref || '');
  function esc(s) { return String(s || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
  function titreGuide(id) { var g = (window.HECG_GUIDES || []).filter(function (x) { return x.id === id; })[0]; return g ? g.titre + ' (v' + g.version + ')' : id; }
  function afficher(tout) {
    var N = window.HECG_NOUVEAUTES || [], vu = localStorage.getItem(CLE) || '';
    var liste = tout ? N.slice(0, 5) : N.filter(function (n) { return n.id > vu; });
    if (!liste.length || document.getElementById('hecgNouv')) return;
    var o = document.createElement('div'); o.id = 'hecgNouv';
    o.style.cssText = 'position:fixed;inset:0;background:rgba(15,23,42,.5);z-index:10010;display:flex;align-items:center;justify-content:center;padding:20px;font-family:system-ui,sans-serif';
    o.innerHTML = '<div style="background:#fff;border-radius:18px;max-width:600px;width:100%;max-height:85vh;overflow:auto;box-shadow:0 30px 70px rgba(15,23,42,.35)">'
      + '<div style="background:#1A4E8A;color:#fff;padding:16px 22px;border-radius:18px 18px 0 0"><div style="font-size:12px;opacity:.8;font-weight:600">Mise à jour du CRM</div><div style="font-size:19px;font-weight:800">Nouveautés de l\'application</div></div>'
      + '<div style="padding:18px 22px;color:#334155;font-size:14px;line-height:1.55">'
      + liste.map(function (n) {
          return '<div style="margin-bottom:16px"><div style="font-weight:800;color:#0f172a">' + esc(n.titre) + ' <span style="font-weight:600;color:#94a3b8;font-size:12px">— ' + esc(n.date) + '</span></div><ul style="margin:6px 0 0 18px;padding:0">'
            + (n.points || []).map(function (p) { return '<li style="margin-bottom:4px;list-style:disc">' + esc(p) + '</li>'; }).join('') + '</ul>'
            + ((n.guides || []).length ? '<div style="font-size:12.5px;margin-top:8px;color:#64748b">Guides mis à jour : ' + n.guides.map(function (g) { return '<a href="guide.html#' + esc(g) + '" style="color:#1A4E8A;font-weight:700">' + esc(titreGuide(g)) + '</a>'; }).join(', ') + '</div>' : '') + '</div>';
        }).join('')
      + '</div><div style="display:flex;justify-content:flex-end;gap:8px;padding:0 22px 18px"><a href="guide.html" style="padding:9px 15px;border-radius:10px;border:1px solid #cbd5e1;color:#334155;font-weight:700;text-decoration:none;font-size:13px">Ouvrir les guides</a>'
      + '<button id="hecgNouvOk" style="padding:9px 15px;border-radius:10px;border:0;background:#F26522;color:#fff;font-weight:700;cursor:pointer;font-size:13px">J\'ai pris connaissance</button></div></div>';
    document.body.appendChild(o);
    var fermer = function () {
      var dernier = N.length ? N[0].id : '';
      if (dernier > vu) {
        localStorage.setItem(CLE, dernier);
        fetch(API, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ action: 'guideLu', sessionToken: u.sessionToken, quoi: 'nouveautes', cible: dernier, detail: liste.map(function (n) { return n.titre; }).join(' | ') }) }).catch(function () {});
      }
      o.remove();
    };
    document.getElementById('hecgNouvOk').onclick = fermer;
    o.addEventListener('click', function (e) { if (e.target === o) o.remove(); });
  }
  window.hecgAfficherNouveautes = afficher;
  function charger(src, ok) { var s = document.createElement('script'); s.src = src; s.onload = ok; s.onerror = function () {}; document.head.appendChild(s); }
  function demarrer() {
    var t = Math.floor(Date.now() / 600000);   // fraîcheur : 10 min
    var suite = function () { setTimeout(function () { afficher(false); }, 800); };
    var avecGuides = function () { if (window.HECG_GUIDES) suite(); else charger('guides.js?t=' + t, suite); };
    if (window.HECG_NOUVEAUTES) avecGuides(); else charger('nouveautes.js?t=' + t, avecGuides);
  }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', demarrer); else demarrer();
})();
