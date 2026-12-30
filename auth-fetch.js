/* Sécurité CRM HECG — chargé en premier par toutes les pages connectées.
   Depuis nov. 2026, le serveur (doPost) n'accepte plus que des appels portant un jeton de session
   valide (sauf login / publicRegister). Ce script ajoute automatiquement le jeton de l'utilisateur
   connecté (localStorage « user ».sessionToken) à chaque appel fetch vers l'Apps Script,
   sans avoir à modifier chaque appel des pages.
   Session expirée → retour à la page de connexion (sauf si window.AUTH_FETCH_NO_REDIRECT, ex. salon.html
   qui garde ses saisies hors ligne et affiche son propre bandeau). */
(function () {
  if (window.__hecgAuthFetch) return;
  window.__hecgAuthFetch = true;
  /* ── Simulation de profil (Paramètres › Voir comme) ──
     Seul CET onglet change d'identité : son « localStorage » est remplacé par une copie propre à l'onglet,
     la vraie session du compte maître n'est ni lue ni modifiée. Le serveur n'accepte que des lectures. */
  const SIMU = 'hecg_simu_ls', brut = { get: Storage.prototype.getItem, set: Storage.prototype.setItem, del: Storage.prototype.removeItem, vider: Storage.prototype.clear };
  let simu = null;
  try {
    const m = location.hash.match(/^#simu=([\w-]+)$/);
    if (m) {
      const cle = 'hecg_simu_' + m[1], v = localStorage.getItem(cle);
      history.replaceState(null, '', location.pathname + location.search);
      if (v) { localStorage.removeItem(cle); sessionStorage.clear(); sessionStorage.setItem(SIMU, JSON.stringify({ user: v })); }
    }
    simu = JSON.parse(sessionStorage.getItem(SIMU) || 'null');
  } catch (e) { simu = null; }
  const finSimu = function (msg) {
    try { brut.vider.call(sessionStorage); } catch (e) {}
    if (msg) alert(msg);
    location.href = 'parametres.html';
  };
  if (simu) {
    const garder = () => brut.set.call(sessionStorage, SIMU, JSON.stringify(simu)), local = window.localStorage, a = k => Object.prototype.hasOwnProperty.call(simu, k);
    Storage.prototype.getItem = function (k) { return this === local ? (a(String(k)) ? simu[String(k)] : null) : brut.get.call(this, k); };
    Storage.prototype.setItem = function (k, v) { if (this !== local) return brut.set.call(this, k, v); simu[String(k)] = String(v); garder(); };
    Storage.prototype.removeItem = function (k) { if (this !== local) return brut.del.call(this, k); if (String(k) !== 'user') { delete simu[String(k)]; garder(); } };
    Storage.prototype.clear = function () { if (this === local) return finSimu(); brut.vider.call(this); garder(); };   // « Déconnexion » termine la simulation
    // Un nouvel onglet ouvert par un lien garderait la vraie session : on l'ouvre depuis cette page pour qu'il reste dans la simulation
    const suivre = function (e) {
      const l = e.target.closest && e.target.closest('a[href]'); if (!l || (e.type === 'auxclick' && e.button !== 1)) return;
      if (!(l.target === '_blank' || e.ctrlKey || e.metaKey || e.shiftKey || e.type === 'auxclick') || l.origin !== location.origin || !/\.html$/.test(l.pathname)) return;
      e.preventDefault(); window.open(l.href);
    };
    document.addEventListener('click', suivre, true); document.addEventListener('auxclick', suivre, true);
    const bandeau = function () {
      let u = {}; try { u = JSON.parse(simu.user); } catch (e) {}
      const b = document.createElement('div'); b.id = 'hecgSimu'; b.setAttribute('role', 'status');
      b.style.cssText = 'position:fixed;left:50%;bottom:14px;transform:translateX(-50%);z-index:2147483000;display:flex;gap:14px;align-items:center;width:max-content;max-width:calc(100vw - 24px);box-sizing:border-box;background:#9a3412;color:#fff;font:600 14px/1.35 system-ui,sans-serif;padding:10px 12px 10px 18px;border-radius:12px;box-shadow:0 6px 24px rgba(0,0,0,.3)';
      const t = document.createElement('span'); t.textContent = 'Vous voyez le CRM comme ' + (u.nom || u.ref) + '. Consultation seulement, rien n’est enregistré.';
      const q = document.createElement('button'); q.type = 'button'; q.textContent = 'Quitter'; q.style.cssText = 'background:#fff;color:#9a3412;font:700 14px system-ui,sans-serif;border:0;border-radius:8px;padding:8px 14px;cursor:pointer;flex:none';
      q.onclick = function () { finSimu(); };
      b.appendChild(t); b.appendChild(q); document.body.appendChild(b);
    };
    if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', bandeau); else bandeau();
  }
  const nativeFetch = window.fetch.bind(window);
  let redirige = false;
  const estApi = url => typeof url === 'string' && /^https:\/\/script\.google\.com\/(a\/)?macros\//.test(url);   // jeton jamais envoyé ailleurs
  // Poste partagé : les données gardées en mémoire par la page sont effacées dès que l'utilisateur change ou se déconnecte
  try {
    const u0 = JSON.parse(localStorage.getItem('user') || '{}'), qui = String(u0.ref || u0.email || u0.nom || ''), avant = sessionStorage.getItem('hecg_proprio');
    if (avant !== qui) { const apres = sessionStorage.getItem('apresConnexion'); sessionStorage.clear(); if (apres) sessionStorage.setItem('apresConnexion', apres); sessionStorage.setItem('hecg_proprio', qui); }
  } catch (e) {}

  window.fetch = function (input, init) {
    const url = typeof input === 'string' ? input : (input && input.url) || '';
    if (!estApi(url)) return nativeFetch(input, init);
    try {
      if (init && typeof init.body === 'string' && init.body.charAt(0) === '{') {
        const u = JSON.parse(localStorage.getItem('user') || '{}');
        if (u.sessionToken) {
          const b = JSON.parse(init.body);
          if (b && (!b.sessionToken || !b._page)) {
            if (!b.sessionToken) b.sessionToken = u.sessionToken;
            if (!b._page) b._page = (location.pathname.split('/').pop() || 'index.html');   // page d'origine (mouchard)
            init = Object.assign({}, init, { body: JSON.stringify(b) });
          }
        }
      }
    } catch (e) { /* corps non JSON : envoyé tel quel */ }
    return nativeFetch(input, init).then(function (res) {
      if (!window.AUTH_FETCH_NO_REDIRECT && !redirige) {
        res.clone().text().then(function (t) {
          if (t.length < 400 && t.indexOf('"sessionExpired":true') !== -1 && !redirige && !/index\.html$|\/$/.test(location.pathname)) {
            redirige = true;
            if (simu) return finSimu('La simulation est terminée (elle dure une heure au plus).');
            try { localStorage.removeItem('user'); } catch (e) {}
            alert('Votre session a expiré ou n\'est plus valide. Merci de vous reconnecter.');
            location.href = 'index.html';
          }
        }).catch(function () {});
      }
      return res;
    });
  };
})();
